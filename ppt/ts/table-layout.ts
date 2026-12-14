/**
 * PowerPoint Web 表格网格求解器与双层绘制构建器（纯 TypeScript 实现）。
 *
 * 严格对齐 `ppteditds.core3.js [29554]` (`TableGridLayout`)、`[35008]` (`CellEdge` 掩码)
 * 以及 `ppteditds.tablepresenter.js [35175]/[63782]` (`TablePresenter`)：
 * - 370840 EMU 零行高回退常量
 * - 水平拉伸系数 `P = frameWidthEmu / sum(columns)`
 * - Row-major 逐格 Wasm 文本高度测量与动态行高扩展（增量加到合并锚点首行 `r`）
 * - 严格两层渲染：第 1 层为表背景+单元格填充+6向边框，第 2 层为顶置文字内容
 */

import type {
  FillModel,
  StrokeModel,
  TableCellModel,
  TableNodeModel,
} from './model-schema.ts';
import type { DecodedShapeTextLayout, PptTextWasmEngine } from './text-wasm-engine.ts';
import { EMU_PER_PX } from './shape-geometry.ts';

const DEFAULT_EMPTY_ROW_HEIGHT_EMU = 370840; // ~29.2 pt

export const CellEdge = {
  None: 0,
  Top: 1,
  Bottom: 2,
  Left: 4,
  Right: 8,
  All: 15,
} as const;

export interface PlacedTableCell {
  rowIndex: number;
  colIndex: number;
  rowSpan: number;
  colSpan: number;
  xPx: number;
  yPx: number;
  widthPx: number;
  heightPx: number;
  fill?: FillModel | null;
  borders: TableCellModel['borders'];
  textOffsetX: number;
  textOffsetY: number;
  textWidthPx: number;
  textHeightPx: number;
  textLayout?: DecodedShapeTextLayout;
  sourceCell: TableCellModel;
}

export interface PlacedTableLayout {
  widthPx: number;
  heightPx: number;
  backgroundFill?: FillModel | null;
  cells: PlacedTableCell[];
  totalLines: number;
}

function buildEdgeMasks(table: TableNodeModel): number[][] {
  const rowCount = table.rows.length;
  const colCount = table.columns.length;
  const masks: number[][] = Array.from({ length: rowCount }, () => Array<number>(colCount).fill(CellEdge.All));

  for (let r0 = 0; r0 < rowCount; r0++) {
    const row = table.rows[r0];
    for (let c0 = 0; c0 < row.cells.length && c0 < colCount; c0++) {
      const cell = row.cells[c0];
      if (cell.hMerge || cell.vMerge) continue;
      if (cell.rowSpan <= 1 && cell.colSpan <= 1) continue;
      const r1 = Math.min(rowCount, r0 + cell.rowSpan);
      const c1 = Math.min(colCount, c0 + cell.colSpan);
      for (let r = r0; r < r1; r++) {
        for (let c = c0; c < c1; c++) {
          let m = 0;
          if (r === r0) m |= CellEdge.Top;
          if (r === r1 - 1) m |= CellEdge.Bottom;
          if (c === c0) m |= CellEdge.Left;
          if (c === c1 - 1) m |= CellEdge.Right;
          masks[r][c] = m;
        }
      }
    }
  }
  return masks;
}

export function layoutTableNode(
  table: TableNodeModel,
  wasm: PptTextWasmEngine,
  slideSizeEmu: { widthEmu: number; heightEmu: number },
): PlacedTableLayout {
  const colCount = table.columns.length;
  const rowCount = table.rows.length;
  if (colCount === 0 || rowCount === 0) {
    return {
      widthPx: table.transform.widthEmu / EMU_PER_PX,
      heightPx: table.transform.heightEmu / EMU_PER_PX,
      backgroundFill: table.backgroundFill,
      cells: [],
      totalLines: 0,
    };
  }

  const colPrefix = new Array<number>(colCount + 1);
  colPrefix[0] = 0;
  for (let c = 0; c < colCount; c++) {
    colPrefix[c + 1] = colPrefix[c] + Math.max(0, table.columns[c]);
  }
  const totalGridWEmu = colPrefix[colCount];
  const frameWEmu = Math.max(1, table.transform.widthEmu);
  const frameHEmu = Math.max(1, table.transform.heightEmu);
  const scaleXRatio = totalGridWEmu > 0 ? frameWEmu / totalGridWEmu : 1;

  const rowHeights = table.rows.map((r) => (r.heightEmu > 0 ? r.heightEmu : DEFAULT_EMPTY_ROW_HEIGHT_EMU));
  const masks = buildEdgeMasks(table);

  // Pass 1 (`cHx`): Row-major 测量未锁定单元格所需文本高度并扩展行高
  for (let r = 0; r < rowCount; r++) {
    const row = table.rows[r];
    for (let c = 0; c < row.cells.length && c < colCount; c++) {
      const cell = row.cells[c];
      const edge = masks[r][c];
      if ((edge & 5) !== 5 || !cell.textBody) continue;
      let endCol = c + 1;
      while (endCol < colCount && (masks[r][endCol] & CellEdge.Left) === 0) endCol++;
      let endRow = r + 1;
      while (endRow < rowCount && (masks[endRow][c] & CellEdge.Top) === 0) endRow++;

      const cellWidthEmu = (colPrefix[endCol] - colPrefix[c]) * scaleXRatio;
      const availWEmu = cellWidthEmu - (cell.marginsEmu.left + cell.marginsEmu.right) * scaleXRatio;
      if (availWEmu <= EMU_PER_PX) continue;

      let spannedHEmu = 0;
      for (let k = r; k < endRow; k++) spannedHEmu += rowHeights[k];

      const isHorizontal = cell.direction === 'horizontal';
      if (isHorizontal) {
        const measured = wasm.layoutShapeText({
          body: cell.textBody,
          boxStyle: { ...cell.textBoxStyle, anchor: 'top', autoFit: 'shape', wrapText: true },
          frameWidthEmu: cellWidthEmu,
          frameHeightEmu: Math.max(spannedHEmu, 10000 * EMU_PER_PX),
          slideWidthEmu: slideSizeEmu.widthEmu,
          slideHeightEmu: slideSizeEmu.heightEmu,
          shapeNodeType: 'Table',
        });
        const measuredEmu = Math.round(measured.totalHeightPx * EMU_PER_PX);
        if (measuredEmu > 0) {
          const reqCellHEmu = measuredEmu + cell.marginsEmu.top + cell.marginsEmu.bottom;
          if (reqCellHEmu > spannedHEmu) {
            rowHeights[r] += reqCellHEmu - spannedHEmu;
          }
        }
      }
    }
  }

  const rowPrefix = new Array<number>(rowCount + 1);
  rowPrefix[0] = 0;
  for (let r = 0; r < rowCount; r++) {
    rowPrefix[r + 1] = rowPrefix[r] + rowHeights[r];
  }
  const totalGridHEmu = rowPrefix[rowCount];
  const scaleYRatio =
    totalGridHEmu > frameHEmu ? 1 : totalGridHEmu > 0 ? Math.max(1, frameHEmu / totalGridHEmu) : 1;

  const finalWidthPx = frameWEmu / EMU_PER_PX;
  const finalHeightPx = (totalGridHEmu * scaleYRatio) / EMU_PER_PX;

  // Pass 2: 构建各控制格精确物理外框，并按细胞格内对齐重新执行最终 Wasm 文本排版
  const placedCells: PlacedTableCell[] = [];
  let totalLines = 0;

  for (let r = 0; r < rowCount; r++) {
    const row = table.rows[r];
    for (let c = 0; c < row.cells.length && c < colCount; c++) {
      const cell = row.cells[c];
      const edge = masks[r][c];
      if ((edge & 5) !== 5) continue;
      let endCol = c + 1;
      while (endCol < colCount && (masks[r][endCol] & CellEdge.Left) === 0) endCol++;
      let endRow = r + 1;
      while (endRow < rowCount && (masks[endRow][c] & CellEdge.Top) === 0) endRow++;

      const logicalLeftEmu = colPrefix[c] * scaleXRatio;
      const cellWEmu = (colPrefix[endCol] - colPrefix[c]) * scaleXRatio;
      const xPx = table.rightToLeft ? finalWidthPx - (logicalLeftEmu + cellWEmu) / EMU_PER_PX : logicalLeftEmu / EMU_PER_PX;
      const yPx = (rowPrefix[r] * scaleYRatio) / EMU_PER_PX;
      const widthPx = cellWEmu / EMU_PER_PX;
      const heightPx = ((rowPrefix[endRow] - rowPrefix[r]) * scaleYRatio) / EMU_PER_PX;

      let textLayout: DecodedShapeTextLayout | undefined;
      if (cell.textBody) {
        textLayout = wasm.layoutShapeText({
          body: cell.textBody,
          boxStyle: {
            ...cell.textBoxStyle,
            anchor: cell.verticalAnchor,
            wrapText: true,
          },
          frameWidthEmu: Math.max(1, widthPx * EMU_PER_PX),
          frameHeightEmu: Math.max(1, heightPx * EMU_PER_PX),
          slideWidthEmu: slideSizeEmu.widthEmu,
          slideHeightEmu: slideSizeEmu.heightEmu,
          shapeNodeType: 'Table',
        });
        totalLines += textLayout.lines.length;
      }

      placedCells.push({
        rowIndex: r,
        colIndex: c,
        rowSpan: endRow - r,
        colSpan: endCol - c,
        xPx,
        yPx,
        widthPx,
        heightPx,
        fill: cell.fill,
        borders: cell.borders,
        textOffsetX: xPx,
        textOffsetY: yPx,
        textWidthPx: Math.max(0, widthPx - (cell.marginsEmu.left + cell.marginsEmu.right) / EMU_PER_PX),
        textHeightPx: Math.max(0, heightPx - (cell.marginsEmu.top + cell.marginsEmu.bottom) / EMU_PER_PX),
        textLayout,
        sourceCell: cell,
      });
    }
  }

  return {
    widthPx: finalWidthPx,
    heightPx: finalHeightPx,
    backgroundFill: table.backgroundFill,
    cells: placedCells,
    totalLines,
  };
}
