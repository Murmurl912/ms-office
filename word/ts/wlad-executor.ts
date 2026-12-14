/**
 * Word Web `wlad.js` 的 1:1 全量去混淆强类型 TypeScript 重写。
 *
 * 直接绑定原生 C++ 页引擎 `page-core.wasm`（完全脱离混淆的 `wlad.js` 与 `vm.runInContext`），
 * 还原所有双向句柄映射、表格跨行列网格推导（`Pak / U$j / aoi`）、LCM 与 LineMeasurer Wasm 桥、
 * 18 字段 `Jfk` 行度量结构体、二进制放置树解码器（`Ifk / Hfk`）、首行段前距坐标补偿（`O1a`）、
 * 行号状态机（`Aek`）以及 `uik` 三索引缓存与增量失效协议（`R1q / ZTq / $Tq / ReportParaInval`）。
 */

import { WASI } from 'node:wasi';
import { BinaryReader, BinaryWriter, deserializeWith, serializeWith } from './binary-codec.ts';
import type { LineCoreEngine, ParagraphMeasureSession } from './line-engine.ts';
import {
  allocPlacedBoxId,
  BlockExitReason,
  boxContainsNodePosition,
  DocumentTreeIndex,
  EMPTY_FIELD_FLAGS,
  mergeFieldFlags,
  ModelNodeKind,
  PlacedBoxKind,
  TWIPS_PER_PX,
  UNITS_PER_PX,
  walkPlacedBoxes,
  type AnyModelNode,
  type BoxEdge,
  type FieldDependencyFlags,
  type FloatingGraphicNode,
  type HeaderFooterNode,
  type LayoutTimeBudget,
  type PageBreakToken,
  type PageDynamicFieldContext,
  type PageExecutorAdapter,
  type PageExecutorResult,
  type ParagraphNode,
  type PlacedBox,
  type PlacedFloatingGraphicBox,
  type PlacedHeaderFooterBox,
  type PlacedLine,
  type PlacedPageBox,
  type PlacedParagraphBox,
  type PlacedSectionBox,
  type PlacedTableBox,
  type PlacedTableCellBox,
  type PlacedTableRowBox,
  type PlacedTrackBox,
  type SectionNode,
  type TableCellNode,
  type TableNode,
  type TableRowNode,
} from './model-schema.ts';

interface PageCoreWasmExports extends WebAssembly.Exports {
  memory: WebAssembly.Memory;
  InitLD(): void;
  InitView(): void;
  DestroyView(): void;
  TermLD(): void;
  FormatPageForTypescriptClient(
    breakHandle: number,
    docRootName: number,
    isIdle: number,
    totalPagesVariant: number,
    odr: number,
  ): number;
  FEqPageBreakRecord(handleA: number, handleB: number): number;
  ReportParaInval(nodeName: number): void;
}

// ============================================================================
// 1. 双向节点句柄映射表 (`ahk`)
// ============================================================================

class WladHandleRegistry {
  private readonly nodeByHandle = new Map<number, AnyModelNode>();
  private readonly handleByNodeId = new Map<number, number>();
  private readonly syntheticTrackBySectionHandle = new Map<number, number>();
  private readonly sectionHandleBySyntheticTrack = new Map<number, number>();
  private nextHandle = 1;

  handleForNode(node: AnyModelNode): number {
    const existing = this.handleByNodeId.get(node.id);
    if (existing !== undefined) return existing;
    const h = this.nextHandle++;
    this.nodeByHandle.set(h, node);
    this.handleByNodeId.set(node.id, h);
    return h;
  }

  nodeFromHandle(handle: number): AnyModelNode {
    if (handle === 0) {
      throw new Error('WladHandleRegistry: nodeFromHandle called with sentinel 0');
    }
    const n = this.nodeByHandle.get(handle);
    if (!n) {
      throw new Error(`WladHandleRegistry: unknown handle ${handle}`);
    }
    return n;
  }

  tryNodeFromHandle(handle: number): AnyModelNode | undefined {
    if (handle === 0) return undefined;
    return this.nodeByHandle.get(handle);
  }

  syntheticTrackForSection(sectionHandle: number): number {
    let trackHandle = this.syntheticTrackBySectionHandle.get(sectionHandle);
    if (trackHandle === undefined) {
      trackHandle = this.nextHandle++;
      this.syntheticTrackBySectionHandle.set(sectionHandle, trackHandle);
      this.sectionHandleBySyntheticTrack.set(trackHandle, sectionHandle);
    }
    return trackHandle;
  }

  isSyntheticTrack(handle: number): boolean {
    return this.sectionHandleBySyntheticTrack.has(handle);
  }

  resolveSectionOrNode(handle: number): AnyModelNode {
    const secHandle = this.sectionHandleBySyntheticTrack.get(handle);
    if (secHandle !== undefined) {
      return this.nodeFromHandle(secHandle);
    }
    return this.nodeFromHandle(handle);
  }

  hasNode(node: AnyModelNode): boolean {
    return this.handleByNodeId.has(node.id);
  }

  removeNode(node: AnyModelNode): void {
    const h = this.handleByNodeId.get(node.id);
    if (h !== undefined) {
      this.nodeByHandle.delete(h);
      this.handleByNodeId.delete(node.id);
      const synth = this.syntheticTrackBySectionHandle.get(h);
      if (synth !== undefined) {
        this.syntheticTrackBySectionHandle.delete(h);
        this.sectionHandleBySyntheticTrack.delete(synth);
      }
    }
  }

  clear(): void {
    this.nodeByHandle.clear();
    this.handleByNodeId.clear();
    this.syntheticTrackBySectionHandle.clear();
    this.sectionHandleBySyntheticTrack.clear();
  }
}

// ============================================================================
// 2. 表格跨行列网格推导 (`Pak / U$j / aoi / Sci / Vci`)
// ============================================================================

interface GridSpanOwner {
  startRow: number;
  rowSpan: number;
  startCol: number;
  colSpan: number;
}

interface GridCellMeta {
  rowIndex: number;
  cellIndex: number;
  gridColumnStart: number;
  colSpan: number;
  rowSpan: number;
  /** 0 = 单行, 1 = 跨行首行, 2 = 跨行中段, 3 = 跨行末行（对应 `B0r` / `Uws`）。 */
  rowSpanPosition: 0 | 1 | 2 | 3;
  /** 是否为横向合并主格右侧的同行占位幽灵格（对应 `z4q` / `Wvs`）。 */
  isHorizontalSpanGhost: boolean;
}

interface TableGridLayoutMap {
  table: TableNode;
  rows: TableRowNode[];
  cellsByRowId: Map<number, TableCellNode[]>;
  cellMetaById: Map<number, GridCellMeta>;
}

function computeRowSpanPosition(owner: GridSpanOwner, rowIndex: number): 0 | 1 | 2 | 3 {
  if (owner.rowSpan <= 1) return 0;
  if (rowIndex === owner.startRow) return 1;
  if (rowIndex === owner.startRow + owner.rowSpan - 1) return 3;
  return 2;
}

function buildTableGridMap(table: TableNode): TableGridLayoutMap {
  const cellsByRowId = new Map<number, TableCellNode[]>();
  const cellMetaById = new Map<number, GridCellMeta>();
  const activeVerticalOwners: Array<GridSpanOwner | undefined> = [];

  for (let rIdx = 0; rIdx < table.rows.length; rIdx++) {
    for (let c = 0; c < activeVerticalOwners.length; c++) {
      const owner = activeVerticalOwners[c];
      if (owner && rIdx >= owner.startRow + owner.rowSpan) {
        activeVerticalOwners[c] = undefined;
      }
    }
    const row = table.rows[rIdx];
    const rowCells = row.cells ?? [];
    cellsByRowId.set(row.id, rowCells);

    const rowHorizontalOwners: Array<GridSpanOwner | undefined> = [];
    let colCursor = 0;
    for (let cIdx = 0; cIdx < rowCells.length; cIdx++) {
      const cell = rowCells[cIdx];
      const existingOwner = activeVerticalOwners[colCursor] ?? rowHorizontalOwners[colCursor];
      if (cell.isGhost && existingOwner !== undefined) {
        cellMetaById.set(cell.id, {
          rowIndex: rIdx,
          cellIndex: cIdx,
          gridColumnStart: colCursor,
          colSpan: 0,
          rowSpan: 0,
          rowSpanPosition: computeRowSpanPosition(existingOwner, rIdx),
          isHorizontalSpanGhost: colCursor > existingOwner.startCol,
        });
        colCursor++;
        continue;
      }

      while ((activeVerticalOwners[colCursor] ?? rowHorizontalOwners[colCursor]) !== undefined) {
        colCursor++;
      }

      if (cell.isGhost) {
        cellMetaById.set(cell.id, {
          rowIndex: rIdx,
          cellIndex: cIdx,
          gridColumnStart: colCursor,
          colSpan: 0,
          rowSpan: 0,
          rowSpanPosition: 0,
          isHorizontalSpanGhost: false,
        });
      } else {
        const colSpan = Math.max(1, cell.colSpan ?? 1);
        const rowSpan = Math.max(1, cell.rowSpan ?? 1);
        const owner: GridSpanOwner = {
          startRow: rIdx,
          rowSpan,
          startCol: colCursor,
          colSpan,
        };
        for (let k = colCursor; k < colCursor + colSpan; k++) {
          rowHorizontalOwners[k] = owner;
        }
        if (rowSpan > 1) {
          for (let k = colCursor; k < colCursor + colSpan; k++) {
            activeVerticalOwners[k] = owner;
          }
        }
        cellMetaById.set(cell.id, {
          rowIndex: rIdx,
          cellIndex: cIdx,
          gridColumnStart: colCursor,
          colSpan,
          rowSpan,
          rowSpanPosition: computeRowSpanPosition(owner, rIdx),
          isHorizontalSpanGhost: false,
        });
      }
      colCursor++;
    }
  }

  return {
    table,
    rows: table.rows,
    cellsByRowId,
    cellMetaById,
  };
}

/** 对应 `aoi`：横向跨列内部幽灵格与无纵向主格的孤立幽灵格对 PTS `page-core.wasm` 隐藏。 */
function isCellHiddenFromWladPts(grid: TableGridLayoutMap, cell: TableCellNode): boolean {
  const meta = grid.cellMetaById.get(cell.id);
  if (meta?.isHorizontalSpanGhost) return true;
  return Boolean(cell.isGhost) && (meta?.rowSpanPosition ?? 0) === 0;
}

// ============================================================================
// 3. Wasm LCM 内容桥 (`ihk`) 与二进制编码器 (`Ygk / Xgk / Sgk / Tgk / Ugk / Vgk / Wgk`)
// ============================================================================

function mapLineNumberRestartCode(mode: number): number {
  switch (mode) {
    case 1:
      return 0; // perPage
    case 2:
      return 1; // perSection
    case 3:
      return 2; // continuous
    case 0:
      return 255; // off
    default:
      return 255;
  }
}

class WladContentBridge {
  readonly tree: DocumentTreeIndex;
  readonly handles: WladHandleRegistry;
  readonly tableGrids = new Map<number, TableGridLayoutMap>();

  constructor(tree: DocumentTreeIndex, handles: WladHandleRegistry) {
    this.tree = tree;
    this.handles = handles;
  }

  getTableGrid(table: TableNode): TableGridLayoutMap {
    let grid = this.tableGrids.get(table.id);
    if (!grid) {
      grid = buildTableGridMap(table);
      this.tableGrids.set(table.id, grid);
    }
    return grid;
  }

  invalidateTableAncestors(node: AnyModelNode): void {
    let cur: AnyModelNode | null = node;
    while (cur) {
      if (cur.kind === ModelNodeKind.Table) {
        this.tableGrids.delete(cur.id);
        break;
      }
      cur = this.tree.getParent(cur);
    }
  }

  encodeDocProps(writer: BinaryWriter): void {
    const firstSec = this.tree.getFirstChild(this.tree.root);
    const firstHandle = firstSec ? this.handles.handleForNode(firstSec) : 0;
    writer.u32(firstHandle);
  }

  encodeSection(sectionHandle: number, writer: BinaryWriter): void {
    const sec = this.handles.nodeFromHandle(sectionHandle) as SectionNode;
    const firstChild = this.tree.getFirstChild(sec);
    const firstChildHandle = firstChild ? this.handles.handleForNode(firstChild) : 0;
    const synthTrackHandle = this.handles.syntheticTrackForSection(sectionHandle);

    // WLAD 原版桥固定读取奇/默认槽位（slot 2）
    const hdr = this.tree.resolveHeaderFooter(sec, true, 2);
    const ftr = this.tree.resolveHeaderFooter(sec, false, 2);
    const hdrHandle = hdr ? this.handles.handleForNode(hdr) : 0;
    const ftrHandle = ftr ? this.handles.handleForNode(ftr) : 0;

    const cols = sec.columns;
    const colCount = Math.max(1, cols.count);
    let colGapTwips: number;
    let colWidthTwips: number;
    if (cols.equalWidth || cols.custom.length === 0) {
      colGapTwips = cols.gapPx * TWIPS_PER_PX;
      colWidthTwips =
        colCount <= 1
          ? sec.bodyWidthPx * TWIPS_PER_PX
          : ((sec.bodyWidthPx - cols.gapPx * (colCount - 1)) / colCount) * TWIPS_PER_PX;
    } else {
      colGapTwips = (cols.custom[0]?.spacePx ?? 0) * TWIPS_PER_PX;
      colWidthTwips = (cols.custom[0]?.widthPx ?? sec.bodyWidthPx) * TWIPS_PER_PX;
    }

    const wladBreakKind = sec.breakCode === 2 ? 0 : sec.breakCode === 1 ? 1 : 2;
    const ln = sec.lineNumbering;
    const rtlFlag = sec.isRtlColumns ? 4 : 0;
    const marginRightPx = Math.max(0, sec.pageWidthPx - sec.bodyOriginXPx - sec.bodyWidthPx);
    const marginBottomPx = Math.max(0, sec.pageHeightPx - sec.bodyOriginYPx - sec.bodyHeightPx);

    writer.u32(1); // sZr.length = 1
    writer.u32(sectionHandle);
    writer.u8(sec.differentFirstPage ? 2 : 0); // yZr
    writer.u16(0); // QZr
    writer.u8(wladBreakKind); // s0r

    // m0r 页边距与分栏几何
    writer.u32(Math.round(sec.pageWidthPx * TWIPS_PER_PX)); // G0r
    writer.u32(Math.round(sec.pageHeightPx * TWIPS_PER_PX)); // I0r
    writer.u32(Math.round(sec.bodyOriginXPx * TWIPS_PER_PX)); // Spr
    writer.u32(Math.round(marginRightPx * TWIPS_PER_PX)); // Mqr
    writer.i32(Math.round(sec.bodyOriginYPx * TWIPS_PER_PX)); // r_r
    writer.i32(Math.round(marginBottomPx * TWIPS_PER_PX)); // n_r
    writer.i32(0); // s_r
    writer.u16(colCount - 1); // AZr
    writer.u8(rtlFlag & 4 ? 1 : 0); // Nqr
    writer.u32(0); // g_r
    writer.u32(0); // h_r
    writer.u32(Math.round(sec.pageWidthPx)); // H0r
    writer.u32(Math.round((sec.footerDistancePx ?? 36) * TWIPS_PER_PX)); // p_r
    writer.u32(rtlFlag); // AHr
    writer.u8(0); // C0r
    writer.i32(Math.round(colGapTwips)); // d_r
    writer.i32(Math.round(colWidthTwips)); // c_r

    // 行号与页码配置
    writer.u16(ln.mode !== 0 ? ln.countBy : 0); // $_r
    writer.u8(mapLineNumberRestartCode(ln.mode)); // Y_a
    writer.u8(sec.pageNumberStart !== null && sec.pageNumberStart !== undefined ? 1 : 0); // J_r
    writer.u32(sec.pageNumberStart ?? 1); // n0r
    writer.u16(Math.max(0, (ln.start ?? 1) - 1)); // Y_r
    writer.u8(0); // PZr
    writer.u8(0); // C_r
    writer.u32(firstChildHandle); // d0r

    writer.u32(synthTrackHandle); // g0r
    writer.u32(hdrHandle); // rug
    writer.u32(ftrHandle); // Nag
  }

  getNextSection(_view: number, secHandle: number): number {
    const sec = this.handles.nodeFromHandle(secHandle);
    const next = this.tree.getNextSibling(this.tree.root, sec);
    return next ? this.handles.handleForNode(next) : 0;
  }

  getFirstPara(_view: number, containerHandle: number): number {
    const container = this.handles.resolveSectionOrNode(containerHandle);
    const first = this.tree.getFirstChild(container);
    return first ? this.handles.handleForNode(first) : 0;
  }

  getNextPara(_view: number, blockHandle: number): number {
    const block = this.handles.nodeFromHandle(blockHandle);
    const parent = this.tree.getParent(block);
    if (!parent) return 0;
    const next = this.tree.getNextSibling(parent, block);
    return next ? this.handles.handleForNode(next) : 0;
  }

  getTextMinHeight(_view: number, paraHandle: number): number {
    const node = this.handles.nodeFromHandle(paraHandle);
    if (node.kind !== ModelNodeKind.Paragraph) return 0;
    let maxWrappedFloatHeightPx = 0;
    for (const fl of node.readerProps.floatingImages ?? []) {
      if (fl.wrapKind !== 0) {
        maxWrappedFloatHeightPx = Math.max(maxWrappedFloatHeightPx, fl.heightPx);
      }
    }
    return Math.round(maxWrappedFloatHeightPx * UNITS_PER_PX);
  }

  encodeParaOrTable(blockHandle: number, writer: BinaryWriter): void {
    const node = this.handles.nodeFromHandle(blockHandle);
    const isTable = node.kind === ModelNodeKind.Table;
    if (isTable) {
      writer.u32(0); // JZr
      writer.i32(0); // U_r
      writer.u8(1); // L_r = true (isTable)
      writer.u8(0); // v0r
      writer.u32(0); // m_r
      writer.u32(0); // l_r
      writer.i32(0); // b_r
      writer.i32(0); // j_r
      writer.i32(0); // i_r
      writer.u16(0); // q_r
      writer.u8(0); // F_r
      writer.u8(0); // pc
      writer.u8(0); // k0r
      writer.u8(0); // j0r
      writer.u8(0); // N_r
      writer.u8(0); // Nqr
      writer.u8(0); // I_r
      writer.u8(0); // D_r
      writer.u8(0); // E_r
      writer.u8(0); // V_r
      writer.u8(0); // G_r
      writer.i32(0); // Mqr
      writer.i32(0); // Spr
      writer.i32(0); // f_r
      writer.u8(0); // H_r
      writer.u32(0); // u0r.IZr
      writer.u32(16777215); // u0r.HZr
      writer.u16(0); // u0r.T_r
      writer.u8(0); // y_r
      writer.u8(0); // F0r
      writer.u8(0); // M_r
      writer.u8(0); // z_r
      writer.u8(0); // K_r
      writer.i32(0); // o_r
      writer.i32(0); // e_r
      writer.i32(-4); // O_r = -4 for table
      writer.i32(blockHandle); // ticket
      writer.u8(0); // Wya
      return;
    }

    const para = node as ParagraphNode;
    const rp = para.readerProps;
    writer.u32(rp.totalCpCount); // JZr
    writer.i32(0); // U_r
    writer.u8(0); // L_r = false
    writer.u8(0); // v0r
    writer.u32(Math.round(rp.spaceBeforePx)); // m_r
    writer.u32(Math.round(rp.spaceAfterPx)); // l_r
    writer.i32(0); // b_r
    writer.i32(0); // j_r
    writer.i32(0); // i_r
    writer.u16(0); // q_r
    writer.u8(0); // F_r
    writer.u8(0); // pc
    writer.u8(0); // k0r
    writer.u8(0); // j0r
    writer.bool(Boolean(rp.widowControl)); // N_r
    writer.u8(0); // Nqr
    writer.bool(Boolean(rp.pageBreakBefore)); // I_r
    writer.bool(Boolean(rp.keepTogether)); // D_r
    writer.bool(Boolean(rp.keepWithNext)); // E_r
    writer.u8(0); // V_r
    writer.u8(0); // G_r
    writer.i32(0); // Mqr
    writer.i32(0); // Spr
    writer.i32(0); // f_r
    writer.bool(Boolean(rp.suppressLineNumbers)); // H_r
    writer.u32(0); // u0r.IZr
    writer.u32(16777215); // u0r.HZr
    writer.u16(0); // u0r.T_r
    writer.u8(0); // y_r
    writer.u8(0); // F0r
    writer.u8(0); // M_r
    writer.u8(0); // z_r
    writer.u8(0); // K_r
    writer.i32(0); // o_r
    writer.i32(0); // e_r
    writer.i32(-1); // O_r = -1 for paragraph
    writer.i32(blockHandle); // ticket
    writer.u8(0); // Wya
  }

  encodeTableProps(tableHandle: number, writer: BinaryWriter): void {
    const tbl = this.handles.nodeFromHandle(tableHandle) as TableNode;
    const align = tbl.alignment === 2 ? 2 : tbl.alignment === 1 ? 1 : 0;
    writer.u8(align);
    writer.u32(0);
  }

  getFirstTableRow(tableHandle: number): number {
    const tbl = this.handles.nodeFromHandle(tableHandle) as TableNode;
    const firstRow = this.getTableGrid(tbl).rows[0];
    return firstRow ? this.handles.handleForNode(firstRow) : 0;
  }

  getNextTableRow(tableHandle: number, rowHandle: number): number {
    const tbl = this.handles.nodeFromHandle(tableHandle) as TableNode;
    const row = this.handles.nodeFromHandle(rowHandle) as TableRowNode;
    const rows = this.getTableGrid(tbl).rows;
    const idx = rows.indexOf(row);
    const next = idx >= 0 ? rows[idx + 1] : undefined;
    return next ? this.handles.handleForNode(next) : 0;
  }

  encodeTableRowProps(rowHandle: number, writer: BinaryWriter): void {
    const row = this.handles.nodeFromHandle(rowHandle) as TableRowNode;
    const tbl = this.tree.getParent(row) as TableNode;
    const grid = this.getTableGrid(tbl);
    const cells = grid.cellsByRowId.get(row.id) ?? [];
    let visibleToPts = 0;
    for (const c of cells) {
      if (!isCellHiddenFromWladPts(grid, c)) visibleToPts++;
    }
    const prefHeightTwips =
      row.preferredHeightPx !== null && row.preferredHeightPx !== undefined
        ? Math.round(row.preferredHeightPx * TWIPS_PER_PX)
        : 0;
    writer.i32(visibleToPts); // Uvs
    writer.u8(0); // iws
    writer.bool(Boolean(row.isHeader)); // kws
    writer.i32(prefHeightTwips); // kSs
  }

  getFirstTableCell(rowHandle: number): number {
    const row = this.handles.nodeFromHandle(rowHandle) as TableRowNode;
    const tbl = this.tree.getParent(row) as TableNode;
    const grid = this.getTableGrid(tbl);
    const cells = grid.cellsByRowId.get(row.id) ?? [];
    const first = cells.find((c) => !isCellHiddenFromWladPts(grid, c));
    return first ? this.handles.handleForNode(first) : 0;
  }

  getNextTableCell(rowHandle: number, cellHandle: number): number {
    const row = this.handles.nodeFromHandle(rowHandle) as TableRowNode;
    const cell = this.handles.nodeFromHandle(cellHandle) as TableCellNode;
    const tbl = this.tree.getParent(row) as TableNode;
    const grid = this.getTableGrid(tbl);
    const cells = grid.cellsByRowId.get(row.id) ?? [];
    for (let idx = cells.indexOf(cell) + 1; idx > 0 && idx < cells.length; idx++) {
      if (!isCellHiddenFromWladPts(grid, cells[idx])) {
        return this.handles.handleForNode(cells[idx]);
      }
    }
    return 0;
  }

  encodeTableCellProps(cellHandle: number, writer: BinaryWriter): void {
    const cell = this.handles.nodeFromHandle(cellHandle) as TableCellNode;
    const row = this.tree.getParent(cell) as TableRowNode;
    const tbl = this.tree.getParent(row) as TableNode;
    const grid = this.getTableGrid(tbl);
    const meta = grid.cellMetaById.get(cell.id);
    const firstChild = this.tree.getFirstChild(cell);
    const firstChildHandle = firstChild ? this.handles.handleForNode(firstChild) : 0;

    let widthUnits = 0;
    if (!cell.isGhost && !meta?.isHorizontalSpanGhost) {
      if (meta) {
        let sumPx = 0;
        const span = Math.max(1, meta.colSpan);
        for (let c = meta.gridColumnStart; c < meta.gridColumnStart + span; c++) {
          sumPx += tbl.columnWidthsPx[c] ?? 0;
        }
        widthUnits =
          sumPx > 0
            ? Math.round(sumPx * UNITS_PER_PX)
            : tbl.columnWidthsPx.length > 0
              ? Math.round(tbl.columnWidthsPx[0] * UNITS_PER_PX)
              : 0;
      } else if (tbl.columnWidthsPx.length > 0) {
        widthUnits = Math.round(tbl.columnWidthsPx[0] * UNITS_PER_PX);
      }
    }

    const pad = cell.paddingPx;
    writer.i32(widthUnits); // Lah
    writer.u32(firstChildHandle); // yws
    writer.i32(Math.round(pad.left * UNITS_PER_PX)); // cws
    writer.i32(Math.round(pad.right * UNITS_PER_PX)); // dws
    writer.i32(Math.round(pad.top * UNITS_PER_PX)); // hws
    writer.i32(Math.round(pad.bottom * UNITS_PER_PX)); // gws
    writer.i32(meta?.rowSpanPosition ?? 0); // Uws
    writer.bool(Boolean(meta?.isHorizontalSpanGhost)); // Wvs
  }

  encodeTableGeometry(tableHandle: number, writer: BinaryWriter): void {
    const tbl = this.handles.nodeFromHandle(tableHandle) as TableNode;
    const colUnits = tbl.columnWidthsPx.map((w) => Math.round(w * UNITS_PER_PX));
    let sumUnits = 0;
    for (const u of colUnits) sumUnits += u;
    writer.i32(colUnits.length); // bws
    writer.u32(colUnits.length); // aws.length
    for (const u of colUnits) writer.i32(u);
    writer.i32(sumUnits); // ews
  }
}

// ============================================================================
// 4. Wasm 行测桥 (`jhk` + 18 字段 `Jfk`)
// ============================================================================

interface WladMeasureLineRecord {
  totalHeightUnits: number; // $Zr
  descentPlusAfterUnits: number; // WZr
  topSpacingPlusJumpUnits: number; // XZr
  spaceBeforeUnits: number; // l2a
  floatJumpUnits: number; // j2a
  rawLineHeightUnits: number; // ZZr
  spaceAfterUnits: number; // VZr
  trailingTrimPlusAfterUnits: number; // a_r
  breakStatusCode: number; // u_r (u8: 0, 3, 6, 8, 9)
  cpConsumed: number; // OZr / NZr / KZr
}

function encodeJfkMeasureLine(rec: WladMeasureLineRecord, writer: BinaryWriter): void {
  writer.i32(rec.totalHeightUnits);
  writer.i32(rec.descentPlusAfterUnits);
  writer.i32(rec.topSpacingPlusJumpUnits);
  writer.i32(rec.spaceBeforeUnits);
  writer.i32(rec.floatJumpUnits);
  writer.i32(0); // m2a
  writer.i32(0); // p2a
  writer.i32(rec.rawLineHeightUnits);
  writer.i32(rec.spaceAfterUnits);
  writer.i32(rec.trailingTrimPlusAfterUnits);
  writer.i32(0); // E0r
  writer.i32(0); // YZr
  writer.i32(0); // Z_r
  writer.u8(rec.breakStatusCode);
  writer.i32(rec.cpConsumed);
  writer.i32(rec.cpConsumed);
  writer.i32(rec.cpConsumed);
  writer.i32(0); // J9c
}

interface ActiveWladMeasureSession {
  para: ParagraphNode;
  session: ParagraphMeasureSession;
  measuredByCp: Map<number, WladMeasureLineRecord>;
  nextCp: number;
  prevBottomPx: number;
}

class WladLineMeasurerBridge {
  private readonly lineEngine: LineCoreEngine;
  private readonly handles: WladHandleRegistry;
  private readonly tree: DocumentTreeIndex;
  private readonly sessions = new Map<number, ActiveWladMeasureSession>();
  private nextSessionId = 1;

  constructor(lineEngine: LineCoreEngine, handles: WladHandleRegistry, tree: DocumentTreeIndex) {
    this.lineEngine = lineEngine;
    this.handles = handles;
    this.tree = tree;
  }

  createSession = (
    paraHandle: number,
    secHandle: number,
    colWidthUnits: number,
    _isMainTrack: number,
    totalPagesVariant: number,
    pageNumber: number,
  ): number => {
    const para = this.handles.nodeFromHandle(paraHandle) as ParagraphNode;
    const sec = this.handles.nodeFromHandle(secHandle) as SectionNode;
    const fieldCtx: PageDynamicFieldContext = {
      pageNumber,
      pageNumberFormat: sec.pageNumberFormat,
      totalPages: totalPagesVariant,
    };
    const colWidthPx = colWidthUnits / UNITS_PER_PX;
    const session = this.lineEngine.createParagraphMeasureSession(para, colWidthPx, null, fieldCtx);
    const id = this.nextSessionId++;
    this.sessions.set(id, {
      para,
      session,
      measuredByCp: new Map(),
      nextCp: 0,
      prevBottomPx: 0,
    });
    return id;
  };

  measureLine = (sessionId: number, targetCp: number): WladMeasureLineRecord | null => {
    const state = this.sessions.get(sessionId);
    if (!state || !state.session.isReadyForMeasure) return null;

    const cached = state.measuredByCp.get(targetCp);
    if (cached) return cached;

    while (state.nextCp <= targetCp) {
      const cp = state.nextCp;
      const { origin, metrics } = state.session.formatLine(cp);
      const rawLineUnits = Math.round(metrics.lineHeightPx * UNITS_PER_PX);
      const trimUnits = Math.round(metrics.trailingTrimPx * UNITS_PER_PX);
      const rawSpan = metrics.endCp - cp;

      let breakStatusCode: number;
      let cpConsumed: number;
      if (metrics.isManualBreak) {
        if (metrics.manualBreakKind === 0) {
          // 手动分页符 \f
          breakStatusCode = metrics.isParaEnd ? 9 : 8;
          cpConsumed = rawSpan;
        } else {
          // 手动分栏符 \x0e
          if (!metrics.isParaEnd) {
            breakStatusCode = 6;
            cpConsumed = rawSpan;
          } else {
            const totalCp = state.session.effectiveTotalCpCount;
            const beforeEop = totalCp - 1;
            if (cp < beforeEop) {
              breakStatusCode = 6;
              cpConsumed = beforeEop - cp;
            } else {
              breakStatusCode = 3;
              cpConsumed = rawSpan;
            }
          }
        }
      } else {
        breakStatusCode = metrics.isParaEnd ? 3 : 0;
        cpConsumed = rawSpan;
      }

      const rp = state.para.readerProps;
      let spaceAfterUnits = 0;
      if (metrics.isParaEnd) {
        let afterPx = rp.spaceAfterPx;
        if (rp.contextualSpacing) {
          const parent = this.tree.getParent(state.para);
          const nextSib = parent ? this.tree.getNextSibling(parent, state.para) : null;
          if (!nextSib || nextSib.kind !== ModelNodeKind.Paragraph || nextSib.readerProps.styleId === rp.styleId) {
            afterPx = 0;
          }
        }
        spaceAfterUnits = Math.round(afterPx * UNITS_PER_PX);
      }

      let spaceBeforeUnits = 0;
      if (cp === 0) {
        let beforePx = rp.spaceBeforePx;
        if (rp.contextualSpacing) {
          const parent = this.tree.getParent(state.para);
          const prevSib = parent ? this.tree.getPrevSibling(parent, state.para) : null;
          if (!prevSib || prevSib.kind !== ModelNodeKind.Paragraph || prevSib.readerProps.styleId === rp.styleId) {
            beforePx = 0;
          }
        }
        spaceBeforeUnits = Math.round(beforePx * UNITS_PER_PX);
      }

      const floatJumpUnits = Math.round((origin.v - state.prevBottomPx) * UNITS_PER_PX);
      const topSpacingPlusJumpUnits = spaceBeforeUnits + floatJumpUnits;
      const ascUnits = Math.round(metrics.ascentPx * UNITS_PER_PX);
      const descUnits = rawLineUnits - ascUnits;
      const totalHeightUnits = ascUnits + descUnits + topSpacingPlusJumpUnits + spaceAfterUnits;
      const descentPlusAfterUnits = descUnits + spaceAfterUnits;

      if (cpConsumed <= 0) {
        throw new Error(`WladLineMeasurerBridge: line consumed 0 CP at para=${state.para.id}, cp=${cp}`);
      }

      const rec: WladMeasureLineRecord = {
        totalHeightUnits,
        descentPlusAfterUnits,
        topSpacingPlusJumpUnits,
        spaceBeforeUnits,
        floatJumpUnits,
        rawLineHeightUnits: rawLineUnits,
        spaceAfterUnits,
        trailingTrimPlusAfterUnits: trimUnits + spaceAfterUnits,
        breakStatusCode,
        cpConsumed,
      };
      state.measuredByCp.set(cp, rec);
      state.nextCp = cp + cpConsumed;
      state.prevBottomPx = origin.v + metrics.lineHeightPx;
      if (cp === targetCp) return rec;
    }

    throw new Error(`WladLineMeasurerBridge: cannot measure mid-line cp=${targetCp} (nextCp=${state.nextCp})`);
  };

  destroySession = (sessionId: number): void => {
    this.sessions.delete(sessionId);
  };
}

// ============================================================================
// 5. `page-core.wasm` 返回结果二进制解码器 (`Ifk / Hfk / Efk / Ffk`)
// ============================================================================

interface RawBoundsUnits {
  left: number;
  top: number;
  width: number;
  height: number;
}

interface RawLineNumberTransition {
  restart: boolean; // T_a
  suppress: boolean; // Q_a
  startValue: number; // h0a
}

interface RawPlacedLine {
  startCp: number;
  endCp: number;
  leftUnits: number;
  topUnits: number;
  dvrAscent: number;
  dvrDescent: number;
  trailingTrimUnits: number;
  topSpaceOffsetUnits: number; // O1a
  topExtraOffsetUnits: number; // X1a
  leftCutUnits: number;
  rightCutUnits: number;
  isFirst: boolean;
  isLast: boolean;
}

interface RawParaElement {
  kind: 0;
  lineNum: RawLineNumberTransition;
  suppressLineNums: boolean;
  nodeHandle: number;
  bounds: RawBoundsUnits;
  dvrSpaceBefore: number;
  lines: RawPlacedLine[];
  isContinuationFromPrev: boolean; // cSa
  hasContinuationToNext: boolean; // bSa
}

interface RawTableCell {
  masterHandle: number; // vws
  noProgress: boolean;
  rowSpanPos: number; // Uws
  bounds: RawBoundsUnits;
  tracks: RawTrack[];
  isContinuationFromPrev: boolean;
  hasContinuationToNext: boolean;
}

interface RawTableRow {
  rowHandle: number;
  bounds: RawBoundsUnits;
  cells: RawTableCell[];
  isRepeatedHeader: boolean; // p_a
  isContinuationFromPrev: boolean;
  hasContinuationToNext: boolean;
}

interface RawTableElement {
  kind: 1;
  nodeHandle: number;
  bounds: RawBoundsUnits;
  dvrSpaceBefore: number;
  rows: RawTableRow[];
  isContinuationFromPrev: boolean;
  hasContinuationToNext: boolean;
}

interface RawTrack {
  ownerHandle: number;
  bounds: RawBoundsUnits;
  elements: Array<RawParaElement | RawTableElement>;
  isContinuationFromPrev: boolean;
  hasContinuationToNext: boolean;
}

interface RawSection {
  sectionHandle: number;
  bounds: RawBoundsUnits;
  balanced: boolean;
  tracks: RawTrack[];
  lineNum?: RawLineNumberTransition;
  isContinuationFromPrev: boolean;
  hasContinuationToNext: boolean;
}

interface RawBreakRecordWire {
  nativeHandle: number; // eUq
  nodeHandles: number[]; // uZr
  positions: Array<{ handle: number; cp: number }>; // fB
  primaryPosIndex: number; // eqa
  canResumeDirty: boolean; // BMb
  odr: number;
  lineNumberCarry?: number; // cca
}

type RawPageResult =
  | {
      kind: 0;
      pageBounds: RawBoundsUnits;
      bodyBounds: RawBoundsUnits;
      sections: RawSection[];
      headerTrack?: RawTrack;
      footerTrack?: RawTrack;
      breakWire: RawBreakRecordWire;
      primarySectionHandle: number;
      pageNumber: number;
      extraDepHandles: number[];
    }
  | {
      kind: 1;
      primarySectionHandle: number;
      pageNumber: number;
      requests: Array<{ paraHandle: number; colWidthUnits: number }>;
    };

function decodeBounds(r: BinaryReader): RawBoundsUnits {
  return {
    left: r.i32(),
    top: r.i32(),
    width: r.i32(),
    height: r.i32(),
  };
}

function decodeLineNumTransition(r: BinaryReader): RawLineNumberTransition {
  return {
    restart: r.bool(),
    suppress: r.bool(),
    startValue: r.i32(),
  };
}

function decodeTrack(r: BinaryReader): RawTrack {
  const ownerHandle = r.u32();
  const bounds = decodeBounds(r);
  const elemCount = r.u32();
  const elements: Array<RawParaElement | RawTableElement> = [];
  for (let i = 0; i < elemCount; i++) {
    const disc = r.u8();
    if (disc === 0) {
      const lineNum = decodeLineNumTransition(r);
      const suppressLineNums = r.bool();
      const nodeHandle = r.u32();
      const pBounds = decodeBounds(r);
      const dvrSpaceBefore = r.i32();
      const lineCount = r.u32();
      const lines: RawPlacedLine[] = [];
      for (let l = 0; l < lineCount; l++) {
        lines.push({
          startCp: r.i32(),
          endCp: r.i32(),
          leftUnits: r.i32(),
          topUnits: r.i32(),
          dvrAscent: r.i32(),
          dvrDescent: r.i32(),
          trailingTrimUnits: r.i32(),
          topSpaceOffsetUnits: r.i32(),
          topExtraOffsetUnits: r.i32(),
          leftCutUnits: r.i32(),
          rightCutUnits: r.i32(),
          isFirst: r.bool(),
          isLast: r.bool(),
        });
      }
      const isContinuationFromPrev = r.bool();
      const hasContinuationToNext = r.bool();
      elements.push({
        kind: 0,
        lineNum,
        suppressLineNums,
        nodeHandle,
        bounds: pBounds,
        dvrSpaceBefore,
        lines,
        isContinuationFromPrev,
        hasContinuationToNext,
      });
    } else if (disc === 1) {
      const nodeHandle = r.u32();
      const tBounds = decodeBounds(r);
      const dvrSpaceBefore = r.i32();
      const rowCount = r.u32();
      const rows: RawTableRow[] = [];
      for (let rw = 0; rw < rowCount; rw++) {
        const rowHandle = r.u32();
        const rBounds = decodeBounds(r);
        const cellCount = r.u32();
        const cells: RawTableCell[] = [];
        for (let cl = 0; cl < cellCount; cl++) {
          const masterHandle = r.u32();
          const noProgress = r.bool();
          const rowSpanPos = r.u8();
          const cBounds = decodeBounds(r);
          const trackCount = r.u32();
          const tracks: RawTrack[] = [];
          for (let tk = 0; tk < trackCount; tk++) {
            tracks.push(decodeTrack(r));
          }
          const cContPrev = r.bool();
          const cContNext = r.bool();
          cells.push({
            masterHandle,
            noProgress,
            rowSpanPos,
            bounds: cBounds,
            tracks,
            isContinuationFromPrev: cContPrev,
            hasContinuationToNext: cContNext,
          });
        }
        const isRepeatedHeader = r.bool();
        const rContPrev = r.bool();
        const rContNext = r.bool();
        rows.push({
          rowHandle,
          bounds: rBounds,
          cells,
          isRepeatedHeader,
          isContinuationFromPrev: rContPrev,
          hasContinuationToNext: rContNext,
        });
      }
      const isContinuationFromPrev = r.bool();
      const hasContinuationToNext = r.bool();
      elements.push({
        kind: 1,
        nodeHandle,
        bounds: tBounds,
        dvrSpaceBefore,
        rows,
        isContinuationFromPrev,
        hasContinuationToNext,
      });
    } else {
      throw new Error(`Unknown WladTrackElement discriminator: ${disc}`);
    }
  }
  const isContinuationFromPrev = r.bool();
  const hasContinuationToNext = r.bool();
  return {
    ownerHandle,
    bounds,
    elements,
    isContinuationFromPrev,
    hasContinuationToNext,
  };
}

function decodeWladPageResult(r: BinaryReader): RawPageResult {
  const kind = r.u8();
  if (kind === 0) {
    const pageBounds = decodeBounds(r);
    const bodyBounds = decodeBounds(r);
    const secCount = r.u32();
    const sections: RawSection[] = [];
    for (let s = 0; s < secCount; s++) {
      const sectionHandle = r.u32();
      const sBounds = decodeBounds(r);
      const balanced = r.bool();
      const trackCount = r.u32();
      const tracks: RawTrack[] = [];
      for (let tk = 0; tk < trackCount; tk++) {
        tracks.push(decodeTrack(r));
      }
      const lineNum = r.bool() ? decodeLineNumTransition(r) : undefined;
      const isContinuationFromPrev = r.bool();
      const hasContinuationToNext = r.bool();
      sections.push({
        sectionHandle,
        bounds: sBounds,
        balanced,
        tracks,
        lineNum,
        isContinuationFromPrev,
        hasContinuationToNext,
      });
    }
    const headerTrack = r.bool() ? decodeTrack(r) : undefined;
    const footerTrack = r.bool() ? decodeTrack(r) : undefined;

    const nativeHandle = r.u32();
    const nodeCount = r.u32();
    const nodeHandles: number[] = [];
    for (let i = 0; i < nodeCount; i++) nodeHandles.push(r.u32());
    const posCount = r.u32();
    const positions: Array<{ handle: number; cp: number }> = [];
    for (let i = 0; i < posCount; i++) {
      positions.push({ handle: r.u32(), cp: r.i32() });
    }
    const primaryPosIndex = r.i32();
    const canResumeDirty = r.bool();
    const odr = r.u32();
    const lineNumberCarry = r.bool() ? r.i32() : undefined;

    const primarySectionHandle = r.u32();
    const pageNumber = r.i32();
    const extraCount = r.u32();
    const extraDepHandles: number[] = [];
    for (let i = 0; i < extraCount; i++) extraDepHandles.push(r.u32());

    return {
      kind: 0,
      pageBounds,
      bodyBounds,
      sections,
      headerTrack,
      footerTrack,
      breakWire: {
        nativeHandle,
        nodeHandles,
        positions,
        primaryPosIndex,
        canResumeDirty,
        odr,
        lineNumberCarry,
      },
      primarySectionHandle,
      pageNumber,
      extraDepHandles,
    };
  }
  if (kind === 1) {
    const primarySectionHandle = r.u32();
    const pageNumber = r.i32();
    const reqCount = r.u32();
    const requests: Array<{ paraHandle: number; colWidthUnits: number }> = [];
    for (let i = 0; i < reqCount; i++) {
      requests.push({ paraHandle: r.u32(), colWidthUnits: r.i32() });
    }
    return {
      kind: 1,
      primarySectionHandle,
      pageNumber,
      requests,
    };
  }
  throw new Error(`Unknown WladPageResult discriminator: ${kind}`);
}

// ============================================================================
// 6. WLAD 原生断点封装 (`nhk`) 与放置盒树构建 (`sik / Afk / Khk / Jhk / rik / qik / Mhk`)
// ============================================================================

export class WladPageBreakToken implements PageBreakToken {
  readonly executorKind = 'wlad' as const;
  readonly wire: RawBreakRecordWire;
  readonly nodes: AnyModelNode[];
  readonly positions: Array<{ node: AnyModelNode; cp: number }>;
  readonly innermostNode: AnyModelNode | null;
  readonly currentChild: AnyModelNode | null;
  readonly innerBreak: PageBreakToken | null = null;
  private readonly equalsNative: (a: number, b: number) => boolean;

  constructor(
    wire: RawBreakRecordWire,
    handles: WladHandleRegistry,
    equalsNative: (a: number, b: number) => boolean,
  ) {
    this.wire = wire;
    this.equalsNative = equalsNative;
    this.nodes = wire.nodeHandles
      .filter((h) => !handles.isSyntheticTrack(h))
      .map((h) => handles.nodeFromHandle(h));
    this.positions = wire.positions.map((p) => {
      if (handles.isSyntheticTrack(p.handle)) {
        throw new Error('WladPageBreakToken: content position cannot reference synthetic track');
      }
      return { node: handles.nodeFromHandle(p.handle), cp: p.cp };
    });
    this.innermostNode =
      wire.primaryPosIndex >= 0 && wire.primaryPosIndex < this.positions.length
        ? this.positions[wire.primaryPosIndex].node
        : null;
    this.currentChild = this.nodes.length > 0 ? this.nodes[0] : this.innermostNode;
  }

  equals(other: PageBreakToken | null): boolean {
    if (!other || other.executorKind !== 'wlad') return false;
    const o = other as WladPageBreakToken;
    if (this.wire.lineNumberCarry !== o.wire.lineNumberCarry || this.wire.odr !== o.wire.odr) {
      return false;
    }
    return this.equalsNative(this.wire.nativeHandle, o.wire.nativeHandle);
  }

  containsMissingOrHiddenNodes(tree: DocumentTreeIndex): boolean {
    for (const n of this.nodes) {
      if (tree.isNodeMissing(n) || tree.isNodeHidden(n)) return true;
    }
    return false;
  }
}

function advanceLineNumber(current: number | undefined, trans: RawLineNumberTransition): number | undefined {
  if (!trans.suppress) {
    return trans.restart || current === undefined ? trans.startValue : current;
  }
  return undefined;
}

function collectParagraphFieldFlags(para: ParagraphNode, startCp: number, endCp: number, isParaEnd: boolean): FieldDependencyFlags {
  const fields = para.readerProps.fields;
  if (!fields || fields.length === 0) return EMPTY_FIELD_FLAGS;
  let usesPage = false;
  let usesCount = false;
  for (const f of fields) {
    if (f.cp < startCp) continue;
    if (!isParaEnd && f.cp >= endCp) continue;
    if (f.type === 0) usesPage = true;
    else if (f.type === 1) usesCount = true;
  }
  if (!usesPage && !usesCount) return EMPTY_FIELD_FLAGS;
  return {
    usesPageNumber: usesPage,
    usesPageCount: usesCount,
    usesFootnoteLink: false,
    usesFootnoteMark: false,
  };
}

function sumChildFieldFlags(edges: readonly BoxEdge[]): FieldDependencyFlags {
  let acc = EMPTY_FIELD_FLAGS;
  for (const edge of edges) {
    acc = mergeFieldFlags(acc, edge.box.fieldFlags);
  }
  return acc;
}

function buildWladParagraphBox(
  raw: RawParaElement,
  lineNumStart: number | undefined,
  lineNumCountBy: number | undefined,
  handles: WladHandleRegistry,
  fieldCtx: PageDynamicFieldContext,
): { box: PlacedParagraphBox; nextLineNum: number | undefined; hoistedTopUnits: number } {
  const para = handles.nodeFromHandle(raw.nodeHandle) as ParagraphNode;
  const hoistedTopUnits = raw.lines[0]?.topSpaceOffsetUnits ?? 0;
  const activeLineNum = lineNumStart !== undefined && !raw.suppressLineNums;

  const lines: PlacedLine[] = [];
  for (let i = 0; i < raw.lines.length; i++) {
    const rl = raw.lines[i];
    const topShift = rl.topSpaceOffsetUnits + rl.topExtraOffsetUnits;
    const ascUnits = rl.dvrAscent - topShift;
    const seqNum = activeLineNum && lineNumStart !== undefined ? lineNumStart + i : undefined;
    lines.push({
      origin: {
        u: rl.leftUnits / UNITS_PER_PX,
        v: (rl.topUnits + topShift - hoistedTopUnits) / UNITS_PER_PX,
      },
      startCp: rl.startCp,
      endCp: rl.endCp,
      ascentPx: ascUnits / UNITS_PER_PX,
      lineHeightPx: (ascUnits + rl.dvrDescent) / UNITS_PER_PX,
      trailingTrimPx: rl.trailingTrimUnits / UNITS_PER_PX,
      isLastInPara: rl.isLast,
      isManualBreak: false,
      manualBreakKind: 0,
      leftCutPx: rl.leftCutUnits / UNITS_PER_PX,
      rightCutPx: rl.rightCutUnits / UNITS_PER_PX,
      lineNumber:
        seqNum !== undefined && lineNumCountBy && lineNumCountBy > 0 && seqNum % lineNumCountBy === 0
          ? seqNum
          : undefined,
    });
  }

  const startCp = raw.lines[0]?.startCp ?? 0;
  const endCp = raw.lines[raw.lines.length - 1]?.endCp ?? 0;
  const isEndOfParagraph = !raw.hasContinuationToNext;
  const fieldFlags = collectParagraphFieldFlags(para, startCp, endCp, isEndOfParagraph);

  const box: PlacedParagraphBox = {
    boxId: allocPlacedBoxId('wlad-para'),
    kind: PlacedBoxKind.Paragraph,
    node: para,
    size: {
      nf: raw.bounds.width / UNITS_PER_PX,
      Qd: (raw.bounds.height - hoistedTopUnits) / UNITS_PER_PX,
    },
    enterBreak: null,
    outgoingBreak: null,
    exitReason: BlockExitReason.Normal,
    fieldFlags,
    extraDependencies: [],
    minReusableHeightPx: 0,
    isDirty: false,
    startCp,
    endCp,
    isEndOfParagraph,
    lines,
    fieldContext: fieldCtx,
  };

  const nextLineNum = activeLineNum && lineNumStart !== undefined ? lineNumStart + raw.lines.length : lineNumStart;
  return { box, nextLineNum, hoistedTopUnits };
}

function buildWladCellBox(
  cellNode: TableCellNode,
  rawCell: RawTableCell | null,
  handles: WladHandleRegistry,
  fieldCtx: PageDynamicFieldContext,
): { box: PlacedTableCellBox; colSpan: number; bumpRowSpan: () => void } {
  const masterNode =
    cellNode.isGhost && rawCell && rawCell.masterHandle !== 0
      ? (handles.nodeFromHandle(rawCell.masterHandle) as TableCellNode)
      : cellNode;
  const colSpan = Math.max(1, masterNode.colSpan || 1);

  if (!rawCell) {
    let spanCounter = 1;
    const ghostBox: PlacedTableCellBox = {
      boxId: allocPlacedBoxId('wlad-cell-ghost'),
      kind: PlacedBoxKind.TableCell,
      node: cellNode,
      size: { nf: 0, Qd: 0 },
      enterBreak: null,
      outgoingBreak: null,
      exitReason: BlockExitReason.Normal,
      fieldFlags: EMPTY_FIELD_FLAGS,
      extraDependencies: [],
      minReusableHeightPx: 0,
      isDirty: false,
      isGhost: true,
      get rowSpanIndex() {
        return spanCounter;
      },
      children: [],
    };
    return {
      box: ghostBox,
      colSpan,
      bumpRowSpan: () => {
        spanCounter++;
      },
    };
  }

  const children: BoxEdge[] = [];
  for (const tk of rawCell.tracks) {
    const builtTrack = buildWladTrackBox(tk, undefined, undefined, masterNode, handles, fieldCtx);
    children.push({
      position: { u: tk.bounds.left / UNITS_PER_PX, v: tk.bounds.top / UNITS_PER_PX },
      box: builtTrack.box,
    });
  }

  let spanCounter = 1;
  const realBox: PlacedTableCellBox = {
    boxId: allocPlacedBoxId('wlad-cell'),
    kind: PlacedBoxKind.TableCell,
    node: masterNode,
    size: {
      nf: rawCell.bounds.width / UNITS_PER_PX,
      Qd: rawCell.bounds.height / UNITS_PER_PX,
    },
    enterBreak: null,
    outgoingBreak: null,
    exitReason: BlockExitReason.Normal,
    fieldFlags: sumChildFieldFlags(children),
    extraDependencies: [],
    minReusableHeightPx: 0,
    isDirty: false,
    isGhost: false,
    get rowSpanIndex() {
      return spanCounter;
    },
    children,
  };
  return {
    box: realBox,
    colSpan,
    bumpRowSpan: () => {
      spanCounter++;
    },
  };
}

function buildWladRowBox(
  rawRow: RawTableRow,
  handles: WladHandleRegistry,
  fieldCtx: PageDynamicFieldContext,
  carriedCells: Array<{ box: PlacedTableCellBox; colSpan: number; bumpRowSpan: () => void } | undefined>,
): PlacedTableRowBox {
  const rowNode = handles.nodeFromHandle(rawRow.rowHandle) as TableRowNode;
  const sourceCells = rowNode.cells ?? [];
  const children: BoxEdge<PlacedTableCellBox>[] = [];

  let ptsCursor = 0;
  let rightEdgePx = 0;
  let skipHorizGhosts = 0;

  for (let u = 0; u < sourceCells.length; u++) {
    const srcCell = sourceCells[u];
    const activeCarry = carriedCells[u];
    const isUnderHorizSpan = skipHorizGhosts > 0;
    if (isUnderHorizSpan) skipHorizGhosts--;

    const ptsCell = !isUnderHorizSpan && ptsCursor < rawRow.cells.length ? rawRow.cells[ptsCursor++] : undefined;
    let builtCell: { box: PlacedTableCellBox; colSpan: number; bumpRowSpan: () => void };

    if (ptsCell === undefined) {
      builtCell = buildWladCellBox(srcCell, null, handles, fieldCtx);
    } else if (srcCell.isGhost) {
      const isCrossPageCarry = activeCarry === undefined && (ptsCell.rowSpanPos === 2 || ptsCell.rowSpanPos === 3);
      if (isCrossPageCarry) {
        if (ptsCell.masterHandle === 0) {
          throw new Error('WladBoxTree: carried merge continuation has no master cell');
        }
        const masterNode = handles.nodeFromHandle(ptsCell.masterHandle) as TableCellNode;
        builtCell = buildWladCellBox(masterNode, ptsCell, handles, fieldCtx);
        carriedCells[u] = builtCell;
        skipHorizGhosts = builtCell.colSpan - 1;
      } else {
        builtCell = buildWladCellBox(srcCell, null, handles, fieldCtx);
        if (activeCarry !== undefined) {
          activeCarry.bumpRowSpan();
          skipHorizGhosts = activeCarry.colSpan - 1;
        }
      }
    } else {
      builtCell = buildWladCellBox(srcCell, ptsCell, handles, fieldCtx);
      carriedCells[u] = builtCell;
      skipHorizGhosts = builtCell.colSpan - 1;
    }

    children.push({
      position: {
        u: ptsCell === undefined ? rightEdgePx : ptsCell.bounds.left / UNITS_PER_PX,
        v: ptsCell === undefined ? 0 : ptsCell.bounds.top / UNITS_PER_PX,
      },
      box: builtCell.box,
    });
    if (ptsCell !== undefined) {
      rightEdgePx = (ptsCell.bounds.left + ptsCell.bounds.width) / UNITS_PER_PX;
    }
  }

  if (ptsCursor !== rawRow.cells.length) {
    throw new Error(`WladBoxTree: row walk consumed ${ptsCursor} of ${rawRow.cells.length} cells reported by PTS`);
  }

  return {
    boxId: allocPlacedBoxId('wlad-row'),
    kind: PlacedBoxKind.TableRow,
    node: rowNode,
    size: {
      nf: rawRow.bounds.width / UNITS_PER_PX,
      Qd: rawRow.bounds.height / UNITS_PER_PX,
    },
    enterBreak: null,
    outgoingBreak: null,
    exitReason: BlockExitReason.Normal,
    fieldFlags: sumChildFieldFlags(children),
    extraDependencies: [],
    minReusableHeightPx: 0,
    isDirty: false,
    isRepeatedHeader: rawRow.isRepeatedHeader,
    isCarriedRow: false,
    children,
  };
}

function buildWladTableBox(
  rawTable: RawTableElement,
  handles: WladHandleRegistry,
  fieldCtx: PageDynamicFieldContext,
): PlacedTableBox {
  const tableNode = handles.nodeFromHandle(rawTable.nodeHandle) as TableNode;
  const children: BoxEdge<PlacedTableRowBox>[] = [];
  const carriedCells = new Array<
    { box: PlacedTableCellBox; colSpan: number; bumpRowSpan: () => void } | undefined
  >(tableNode.columnWidthsPx.length);
  let inHeaderPrefix = true;

  for (let i = 0; i < rawTable.rows.length; i++) {
    const rw = rawTable.rows[i];
    if (inHeaderPrefix && !rw.isRepeatedHeader) {
      inHeaderPrefix = false;
      carriedCells.fill(undefined);
    }
    const rowBox = buildWladRowBox(rw, handles, fieldCtx, carriedCells);
    if (i === rawTable.rows.length - 1) {
      rowBox.isLastFragmentOnPage = true;
    }
    children.push({
      position: { u: rw.bounds.left / UNITS_PER_PX, v: rw.bounds.top / UNITS_PER_PX },
      box: rowBox,
    });
  }

  return {
    boxId: allocPlacedBoxId('wlad-table'),
    kind: PlacedBoxKind.Table,
    node: tableNode,
    size: {
      nf: rawTable.bounds.width / UNITS_PER_PX,
      Qd: rawTable.bounds.height / UNITS_PER_PX,
    },
    enterBreak: null,
    outgoingBreak: null,
    exitReason: BlockExitReason.Normal,
    fieldFlags: sumChildFieldFlags(children),
    extraDependencies: [],
    minReusableHeightPx: 0,
    isDirty: false,
    children,
  };
}

function buildWladTrackBox(
  rawTrack: RawTrack,
  initialLineNum: number | undefined,
  lineNumCountBy: number | undefined,
  ownerNode: AnyModelNode,
  handles: WladHandleRegistry,
  fieldCtx: PageDynamicFieldContext,
): { box: PlacedTrackBox; nextLineNum: number | undefined } {
  let lineNum = initialLineNum;
  const children: BoxEdge[] = [];

  for (const elem of rawTrack.elements) {
    if (elem.kind === 0) {
      lineNum = advanceLineNumber(lineNum, elem.lineNum);
      const builtPara = buildWladParagraphBox(elem, lineNum, lineNumCountBy, handles, fieldCtx);
      children.push({
        position: {
          u: elem.bounds.left / UNITS_PER_PX,
          v: (elem.bounds.top + builtPara.hoistedTopUnits) / UNITS_PER_PX,
        },
        box: builtPara.box,
        spaceBeforePx: builtPara.hoistedTopUnits / UNITS_PER_PX,
        spaceAfterPx: 0,
      });
      lineNum = builtPara.nextLineNum;
    } else {
      const tableBox = buildWladTableBox(elem, handles, fieldCtx);
      children.push({
        position: {
          u: elem.bounds.left / UNITS_PER_PX,
          v: elem.bounds.top / UNITS_PER_PX,
        },
        box: tableBox,
        spaceBeforePx: 0,
        spaceAfterPx: 0,
      });
    }
  }

  return {
    box: {
      boxId: allocPlacedBoxId('wlad-track'),
      kind: PlacedBoxKind.Track,
      node: ownerNode,
      size: {
        nf: rawTrack.bounds.width / UNITS_PER_PX,
        Qd: rawTrack.bounds.height / UNITS_PER_PX,
      },
      enterBreak: null,
      outgoingBreak: null,
      exitReason: BlockExitReason.Normal,
      fieldFlags: sumChildFieldFlags(children),
      extraDependencies: [],
      minReusableHeightPx: 0,
      isDirty: false,
      children,
    },
    nextLineNum: lineNum,
  };
}

function collectPageFloatingGraphics(edges: readonly BoxEdge[], originX = 0, originY = 0): BoxEdge<PlacedFloatingGraphicBox>[] {
  const out: BoxEdge<PlacedFloatingGraphicBox>[] = [];
  for (const edge of edges) {
    const bx = originX + edge.position.u;
    const by = originY + edge.position.v;
    const b = edge.box;
    if ('children' in b && Array.isArray(b.children)) {
      out.push(...collectPageFloatingGraphics(b.children, bx, by));
    }
    if (b.kind === PlacedBoxKind.Paragraph && b.startCp === 0) {
      for (const fl of b.node.readerProps.floatingImages ?? []) {
        const graphicBox: PlacedFloatingGraphicBox = {
          boxId: allocPlacedBoxId('wlad-float'),
          kind: PlacedBoxKind.FloatingGraphic,
          node: fl as FloatingGraphicNode,
          size: { nf: fl.widthPx, Qd: fl.heightPx },
          enterBreak: null,
          outgoingBreak: null,
          exitReason: BlockExitReason.Normal,
          fieldFlags: EMPTY_FIELD_FLAGS,
          extraDependencies: [],
          minReusableHeightPx: 0,
          isDirty: false,
        };
        const fx = fl.horizontalRef === 'page' ? fl.offsetXPx : bx + fl.offsetXPx;
        const fy = fl.verticalRef === 'page' ? fl.offsetYPx : by + fl.offsetYPx;
        out.push({
          position: { u: fx, v: fy },
          box: graphicBox,
        });
      }
    }
  }
  return out;
}

function buildWladPageBox(
  raw: Extract<RawPageResult, { kind: 0 }>,
  totalPagesVariant: number,
  incomingBreak: WladPageBreakToken | null,
  handles: WladHandleRegistry,
  tree: DocumentTreeIndex,
  equalsNative: (a: number, b: number) => boolean,
): PlacedPageBox {
  const primarySection = handles.nodeFromHandle(raw.primarySectionHandle) as SectionNode;
  const fieldCtx: PageDynamicFieldContext = {
    pageNumber: raw.pageNumber,
    pageNumberFormat: primarySection.pageNumberFormat,
    totalPages: totalPagesVariant,
  };

  let lineNumCarry = incomingBreak?.wire.lineNumberCarry;
  const children: BoxEdge[] = [];

  if (raw.headerTrack) {
    const hdrNode = handles.nodeFromHandle(raw.headerTrack.ownerHandle) as HeaderFooterNode;
    const hdrTrack = buildWladTrackBox(raw.headerTrack, undefined, undefined, hdrNode, handles, fieldCtx);
    const hdrBox: PlacedHeaderFooterBox = {
      boxId: allocPlacedBoxId('wlad-header'),
      kind: PlacedBoxKind.Header,
      node: hdrNode,
      size: {
        nf: raw.headerTrack.bounds.width / UNITS_PER_PX,
        Qd: raw.headerTrack.bounds.height / UNITS_PER_PX,
      },
      enterBreak: null,
      outgoingBreak: null,
      exitReason: BlockExitReason.Normal,
      fieldFlags: hdrTrack.box.fieldFlags,
      extraDependencies: [],
      minReusableHeightPx: 0,
      isDirty: false,
      children: [{ position: { u: 0, v: 0 }, box: hdrTrack.box }],
      fieldContext: fieldCtx,
    };
    children.push({
      position: {
        u: raw.headerTrack.bounds.left / UNITS_PER_PX,
        v: raw.headerTrack.bounds.top / UNITS_PER_PX,
      },
      box: hdrBox,
    });
  }

  for (const rawSec of raw.sections) {
    const secNode = handles.nodeFromHandle(rawSec.sectionHandle) as SectionNode;
    const lnCountBy = secNode.lineNumbering.mode !== 0 ? secNode.lineNumbering.countBy : undefined;
    if (rawSec.lineNum) {
      lineNumCarry = advanceLineNumber(lineNumCarry, rawSec.lineNum);
    }
    const secTracks: BoxEdge<PlacedTrackBox>[] = [];
    for (const tk of rawSec.tracks) {
      const builtTk = buildWladTrackBox(tk, lineNumCarry, lnCountBy, secNode, handles, fieldCtx);
      secTracks.push({
        position: { u: tk.bounds.left / UNITS_PER_PX, v: tk.bounds.top / UNITS_PER_PX },
        box: builtTk.box,
      });
      lineNumCarry = builtTk.nextLineNum;
    }
    const secBox: PlacedSectionBox = {
      boxId: allocPlacedBoxId('wlad-sec'),
      kind: PlacedBoxKind.Section,
      node: secNode,
      size: {
        nf: rawSec.bounds.width / UNITS_PER_PX,
        Qd: rawSec.bounds.height / UNITS_PER_PX,
      },
      enterBreak: null,
      outgoingBreak: null,
      exitReason: BlockExitReason.Normal,
      fieldFlags: sumChildFieldFlags(secTracks),
      extraDependencies: [],
      minReusableHeightPx: 0,
      isDirty: false,
      balanced: rawSec.balanced,
      children: secTracks,
    };
    children.push({
      position: { u: rawSec.bounds.left / UNITS_PER_PX, v: rawSec.bounds.top / UNITS_PER_PX },
      box: secBox,
    });
  }

  if (raw.footerTrack) {
    const ftrNode = handles.nodeFromHandle(raw.footerTrack.ownerHandle) as HeaderFooterNode;
    const ftrTrack = buildWladTrackBox(raw.footerTrack, undefined, undefined, ftrNode, handles, fieldCtx);
    const ftrBox: PlacedHeaderFooterBox = {
      boxId: allocPlacedBoxId('wlad-footer'),
      kind: PlacedBoxKind.Footer,
      node: ftrNode,
      size: {
        nf: raw.footerTrack.bounds.width / UNITS_PER_PX,
        Qd: raw.footerTrack.bounds.height / UNITS_PER_PX,
      },
      enterBreak: null,
      outgoingBreak: null,
      exitReason: BlockExitReason.Normal,
      fieldFlags: ftrTrack.box.fieldFlags,
      extraDependencies: [],
      minReusableHeightPx: 0,
      isDirty: false,
      children: [{ position: { u: 0, v: 0 }, box: ftrTrack.box }],
      fieldContext: fieldCtx,
    };
    children.push({
      position: {
        u: raw.footerTrack.bounds.left / UNITS_PER_PX,
        v: raw.footerTrack.bounds.top / UNITS_PER_PX,
      },
      box: ftrBox,
    });
  }

  const floatEdges = collectPageFloatingGraphics(children);
  const allChildren = floatEdges.length > 0 ? [...children, ...floatEdges] : children;
  const fieldFlags = sumChildFieldFlags(allChildren);

  raw.breakWire.lineNumberCarry = lineNumCarry;
  const outgoingBreak =
    raw.breakWire.nativeHandle === 0 ? null : new WladPageBreakToken(raw.breakWire, handles, equalsNative);

  const extraDependencies = raw.extraDepHandles
    .filter((h) => !handles.isSyntheticTrack(h))
    .map((h) => handles.nodeFromHandle(h));

  const pageSize = {
    nf: raw.pageBounds.width / UNITS_PER_PX,
    Qd: raw.pageBounds.height / UNITS_PER_PX,
  };

  return {
    boxId: allocPlacedBoxId('wlad-page'),
    kind: PlacedBoxKind.Page,
    node: tree.root,
    physicalPageNumber: raw.pageNumber,
    pageNumber: raw.pageNumber,
    pageNumberFormat: primarySection.pageNumberFormat,
    totalPagesVariant: fieldFlags.usesPageCount ? totalPagesVariant : null,
    size: pageSize,
    specifiedPageSize: pageSize,
    bodyRect: {
      origin: {
        u: raw.bodyBounds.left / UNITS_PER_PX,
        v: raw.bodyBounds.top / UNITS_PER_PX,
      },
      size: {
        nf: raw.bodyBounds.width / UNITS_PER_PX,
        Qd: raw.bodyBounds.height / UNITS_PER_PX,
      },
    },
    enterBreak: incomingBreak,
    outgoingBreak,
    exitReason: BlockExitReason.Normal,
    fieldFlags,
    extraDependencies,
    minReusableHeightPx: 0,
    isDirty: false,
    children: allChildren,
    ownerWrapper: null,
  };
}

// ============================================================================
// 7. WLAD 页执行器适配器 (`uik` — 实现 `PageExecutorAdapter`)
// ============================================================================

export class WladPageExecutor implements PageExecutorAdapter {
  readonly executorName = 'wlad' as const;
  private readonly tree: DocumentTreeIndex;
  private readonly lineEngine: LineCoreEngine;
  private readonly handles = new WladHandleRegistry();
  private readonly contentBridge: WladContentBridge;
  private readonly measurerBridge: WladLineMeasurerBridge;
  private readonly wasmExports: PageCoreWasmExports;
  private disposed = false;

  /** `R1q`：按入站断点 `innermostNode.id | null` 分桶的已缓存页面集合。 */
  private readonly pagesByEnterNodeKey = new Map<number | null, Set<PlacedPageBox>>();
  /** `ZTq`：可见节点 ID -> 包含该节点的已注册页面集合。 */
  private readonly pagesByVisibleNodeId = new Map<number, Set<PlacedPageBox>>();
  /** `$Tq`：额外依赖节点 ID -> 探查过该节点的已注册页面集合。 */
  private readonly pagesByExtraDepNodeId = new Map<number, Set<PlacedPageBox>>();

  constructor(pageWasmBytes: Uint8Array, tree: DocumentTreeIndex, lineEngine: LineCoreEngine) {
    this.tree = tree;
    this.lineEngine = lineEngine;
    this.contentBridge = new WladContentBridge(tree, this.handles);
    this.measurerBridge = new WladLineMeasurerBridge(lineEngine, this.handles, tree);

    const pageModule = new WebAssembly.Module(pageWasmBytes);
    const wasi = new WASI({ version: 'preview1', args: [], env: {}, preopens: {} });
    let exportsRef: PageCoreWasmExports | null = null;

    const writeStruct = <T>(
      value: T,
      encoder: (val: T, writer: BinaryWriter) => void,
      ptr: number,
      maxLen = Infinity,
    ): number => {
      const bytes = serializeWith(value, encoder);
      if (exportsRef && bytes.byteLength <= maxLen) {
        new Uint8Array(exportsRef.memory.buffer, ptr, bytes.byteLength).set(bytes);
      }
      return bytes.byteLength;
    };

    const imports: WebAssembly.Imports = {
      wasi_snapshot_preview1: wasi.wasiImport as WebAssembly.ModuleImports,
      Client: {
        ReportErrorTag: (severity: number, tag: number): void => {
          if (severity >= 2) {
            throw new Error(`page-core.wasm fatal error: severity=${severity}, tag=${tag}`);
          }
        },
        LogTrace: (): void => {},
      },
      LineMeasurer: {
        CreateMeasurementSession: this.measurerBridge.createSession,
        MeasureLine: (sessionId: number, cp: number, outPtr: number): number => {
          const rec = this.measurerBridge.measureLine(sessionId, cp);
          if (!rec) return 0;
          writeStruct(rec, encodeJfkMeasureLine, outPtr);
          return 1;
        },
        DestroyMeasurementSession: this.measurerBridge.destroySession,
      },
      LCM: {
        GetDocProps: (_a: number, _b: number, ptr: number): number =>
          writeStruct(null, (_v, w) => this.contentBridge.encodeDocProps(w), ptr),
        GetSection: (_a: number, secH: number, ptr: number, maxLen: number): number =>
          writeStruct(secH, (h, w) => this.contentBridge.encodeSection(h, w), ptr, maxLen),
        GetNextSection: (a: number, secH: number): number => this.contentBridge.getNextSection(a, secH),
        GetFirstPara: (a: number, contH: number): number => this.contentBridge.getFirstPara(a, contH),
        GetNextPara: (a: number, blkH: number): number => this.contentBridge.getNextPara(a, blkH),
        GetTextMinHeight: (a: number, pH: number): number => this.contentBridge.getTextMinHeight(a, pH),
        GetPara: (_a: number, blkH: number, ptr: number): number =>
          writeStruct(blkH, (h, w) => this.contentBridge.encodeParaOrTable(h, w), ptr),
        GetTableProps: (_a: number, tblH: number, ptr: number): number =>
          writeStruct(tblH, (h, w) => this.contentBridge.encodeTableProps(h, w), ptr),
        GetFirstTableRow: (_a: number, tblH: number): number => this.contentBridge.getFirstTableRow(tblH),
        GetNextTableRow: (_a: number, tblH: number, rowH: number): number =>
          this.contentBridge.getNextTableRow(tblH, rowH),
        GetTableRowProps: (_a: number, rowH: number, ptr: number): number =>
          writeStruct(rowH, (h, w) => this.contentBridge.encodeTableRowProps(h, w), ptr),
        GetFirstTableCell: (_a: number, rowH: number): number => this.contentBridge.getFirstTableCell(rowH),
        GetNextTableCell: (_a: number, rowH: number, cellH: number): number =>
          this.contentBridge.getNextTableCell(rowH, cellH),
        GetTableCellProps: (_a: number, cellH: number, ptr: number): number =>
          writeStruct(cellH, (h, w) => this.contentBridge.encodeTableCellProps(h, w), ptr),
        GetTableGeometry: (_a: number, tblH: number, _c: number, ptr: number): number =>
          writeStruct(tblH, (h, w) => this.contentBridge.encodeTableGeometry(h, w), ptr),
      },
    };

    const instance = new WebAssembly.Instance(pageModule, imports);
    wasi.initialize(instance);
    exportsRef = instance.exports as PageCoreWasmExports;
    this.wasmExports = exportsRef;
    this.wasmExports.InitLD();
    this.wasmExports.InitView();
  }

  private findCachedPage(
    incomingBreak: WladPageBreakToken | null,
    totalPagesVariant: number,
  ): PlacedPageBox | null {
    const bucketKey = incomingBreak?.innermostNode?.id ?? null;
    const bucket = this.pagesByEnterNodeKey.get(bucketKey);
    if (!bucket) return null;
    for (const candidate of bucket) {
      if (candidate.isDirty) continue;
      const enterMatches =
        candidate.enterBreak === null ? incomingBreak === null : candidate.enterBreak.equals(incomingBreak);
      if (!enterMatches) continue;
      if (candidate.totalPagesVariant !== null && candidate.totalPagesVariant !== totalPagesVariant) continue;
      if (this.isBreakInvalid(candidate.outgoingBreak)) continue;
      return candidate;
    }
    return null;
  }

  formatPage(
    incomingBreak: PageBreakToken | null,
    budget: LayoutTimeBudget,
    totalPagesVariant: number,
    isIdlePass: boolean,
  ): PageExecutorResult {
    const wladBreak = incomingBreak as WladPageBreakToken | null;
    const cached = this.findCachedPage(wladBreak, totalPagesVariant);
    if (cached) {
      return { kind: 0, box: cached, fromCache: true };
    }
    if (!budget.hasRemainingTime) {
      return { kind: 1, needsMeasurement: false, pendingParagraphs: [] };
    }

    const rootHandle = this.handles.handleForNode(this.tree.root);
    const inHandle = wladBreak ? wladBreak.wire.nativeHandle : 0;
    const inOdr = wladBreak ? wladBreak.wire.odr : 0;

    // 同步预热 NeedsMeasure 循环：我们在同一进程持有 LineCoreEngine，可直接满足 Wasm 段落预热请求
    for (let attempt = 0; attempt < 16; attempt++) {
      const resPtr = this.wasmExports.FormatPageForTypescriptClient(
        inHandle,
        rootHandle,
        isIdlePass ? 1 : 0,
        Math.max(1, totalPagesVariant),
        inOdr,
      );
      const raw = deserializeWith(this.wasmExports.memory.buffer, resPtr, decodeWladPageResult);
      if (raw.kind === 1) {
        const pending: ParagraphNode[] = [];
        for (const req of raw.requests) {
          const pNode = this.handles.tryNodeFromHandle(req.paraHandle);
          if (pNode && pNode.kind === ModelNodeKind.Paragraph) {
            this.lineEngine.getOrCreateParagraphHandle(pNode);
            pending.push(pNode);
          }
        }
        if (attempt < 15 && pending.length > 0) {
          continue;
        }
        return { kind: 1, needsMeasurement: true, pendingParagraphs: pending };
      }

      const pageBox = buildWladPageBox(
        raw,
        Math.max(1, totalPagesVariant),
        wladBreak,
        this.handles,
        this.tree,
        (a, b) => this.wasmExports.FEqPageBreakRecord(a, b) !== 0,
      );
      return { kind: 0, box: pageBox, fromCache: false };
    }

    throw new Error('WladPageExecutor: exceeded max NeedsMeasure retry iterations');
  }

  registerPageOwnership(pageBox: PlacedPageBox, wrapper: { page: PlacedPageBox }): void {
    pageBox.ownerWrapper = wrapper;
    const bucketKey = pageBox.enterBreak?.innermostNode?.id ?? null;
    let bucket = this.pagesByEnterNodeKey.get(bucketKey);
    if (!bucket) {
      bucket = new Set();
      this.pagesByEnterNodeKey.set(bucketKey, bucket);
    }
    bucket.add(pageBox);

    walkPlacedBoxes(pageBox, (b: PlacedBox) => {
      let set = this.pagesByVisibleNodeId.get(b.node.id);
      if (!set) {
        set = new Set();
        this.pagesByVisibleNodeId.set(b.node.id, set);
      }
      set.add(pageBox);
    });

    for (const dep of pageBox.extraDependencies) {
      let set = this.pagesByExtraDepNodeId.get(dep.id);
      if (!set) {
        set = new Set();
        this.pagesByExtraDepNodeId.set(dep.id, set);
      }
      set.add(pageBox);
    }
  }

  releasePageOwnership(pageBox: PlacedPageBox): void {
    pageBox.ownerWrapper = null;
    const bucketKey = pageBox.enterBreak?.innermostNode?.id ?? null;
    const bucket = this.pagesByEnterNodeKey.get(bucketKey);
    if (bucket) {
      bucket.delete(pageBox);
      if (bucket.size === 0) this.pagesByEnterNodeKey.delete(bucketKey);
    }

    walkPlacedBoxes(pageBox, (b: PlacedBox) => {
      const set = this.pagesByVisibleNodeId.get(b.node.id);
      if (set) {
        set.delete(pageBox);
        if (set.size === 0) this.pagesByVisibleNodeId.delete(b.node.id);
      }
    });

    for (const dep of pageBox.extraDependencies) {
      const set = this.pagesByExtraDepNodeId.get(dep.id);
      if (set) {
        set.delete(pageBox);
        if (set.size === 0) this.pagesByExtraDepNodeId.delete(dep.id);
      }
    }
  }

  invalidateNode(node: AnyModelNode, onDirtyPage?: (pageBox: PlacedPageBox) => void): void {
    this.contentBridge.invalidateTableAncestors(node);
    if (node.kind === ModelNodeKind.Paragraph) {
      this.lineEngine.invalidateParagraph(node.id);
    }
    if (this.handles.hasNode(node)) {
      const h = this.handles.handleForNode(node);
      this.wasmExports.ReportParaInval(h);
    }

    const visiblePages = this.pagesByVisibleNodeId.get(node.id);
    if (visiblePages) {
      for (const p of visiblePages) {
        p.isDirty = true;
        onDirtyPage?.(p);
      }
    }
    const extraPages = this.pagesByExtraDepNodeId.get(node.id);
    if (extraPages) {
      for (const p of extraPages) {
        p.isDirty = true;
        onDirtyPage?.(p);
      }
    }
  }

  resetAll(): void {
    this.contentBridge.tableGrids.clear();
    this.wasmExports.DestroyView();
    this.wasmExports.InitView();
    this.pagesByEnterNodeKey.clear();
    this.pagesByVisibleNodeId.clear();
    this.pagesByExtraDepNodeId.clear();
    this.handles.clear();
  }

  findPagesContainingPosition(node: AnyModelNode, cp?: number): PlacedPageBox[] {
    const candidates = this.pagesByVisibleNodeId.get(node.id);
    if (!candidates) return [];
    const res: PlacedPageBox[] = [];
    for (const page of candidates) {
      if (boxContainsNodePosition(page, node, cp)) {
        res.push(page);
      }
    }
    return res;
  }

  canResumeFromDirtyBreak(breakToken: PageBreakToken | null): boolean {
    if (breakToken === null) return true;
    if (breakToken.executorKind !== 'wlad') return false;
    const wb = breakToken as WladPageBreakToken;
    if (!wb.wire.canResumeDirty || wb.containsMissingOrHiddenNodes(this.tree)) return false;
    for (const n of wb.nodes) {
      if (!this.handles.hasNode(n)) return false;
    }
    return true;
  }

  isBreakInvalid(breakToken: PageBreakToken | null): boolean {
    if (breakToken === null) return false;
    return breakToken.containsMissingOrHiddenNodes(this.tree);
  }

  dispose(): void {
    if (this.disposed) return;
    this.disposed = true;
    this.wasmExports.DestroyView();
    this.wasmExports.TermLD();
  }
}
