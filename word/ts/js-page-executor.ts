/**
 * Word Web `main.js` **JS 页执行器**（`edc → KL → Noi → sPb → W6b → oPb → A6b → lTg → mQb/sOb & oQb/VOb/ZOb`）
 * 的 1:1 全量去混淆强类型 TypeScript 重写。
 *
 * 完整支持 `WLAD Wasm` 未覆盖的客户端高级版式能力：
 * - 页级脚注与正文高度 16px 步长二分协商（`W6b / tPb / C6b`，支持 `pageBottom` 与 `beneathText` 及多栏脚注）；
 * - 分节三槽页眉页脚继承选择（`首页 First / 偶页 Even / 奇页 Odd` + `40%` 页高上限测量）；
 * - 同页连续分节符堆叠（`oPb`）与多栏尾节 16px 倍增 + 二分栏高平衡（`A6b`）；
 * - 栏内自动段距（`bPb / dPb`）、段距折叠（`max(0, nextBefore - prevAfter)`）、同样式上下文段距抑制（`MB`）、
 *   段落上下边框占位（`aPb / cPb`）及 `keepWithNext` 安全切点回滚与 `extraDependencies` 记录（`lTg`）；
 * - 单矩形浮动图文环绕切口（`pOb / Ped`）、行尾间距裁剪（`Nfb`）、孤行控制（`Pdc`）与同页保持（`mQb / sOb`）；
 * - 表格两遍分页（`VOb` Pass 1 高度求解 + 重复表头 + 跨页纵向合并携带行补齐；`ZOb` Pass 2 锁定行高 + 垂直对齐 + `XOb/WOb` 合成）；
 * - `KL` 子盒记忆化缓存（含 `v5a` `minReusableHeightPx` 快速高度复用与增量节点标脏失效）。
 */

import type { FloatCutoutRectPx, LineCoreEngine } from './line-engine.ts';
import {
  allocPlacedBoxId,
  BlockExitReason,
  boxContainsNodePosition,
  DocumentTreeIndex,
  EMPTY_FIELD_FLAGS,
  formatWordCounter,
  INFINITE_HEIGHT_PX,
  mergeFieldFlags,
  ModelNodeKind,
  PlacedBoxKind,
  walkPlacedBoxes,
  type AnyModelNode,
  type BlockNode,
  type BoxEdge,
  type FieldDependencyFlags,
  type FloatingGraphicNode,
  type FootnoteStoryNode,
  type HeaderFooterNode,
  type LayoutTimeBudget,
  type PageBreakToken,
  type PageDynamicFieldContext,
  type PageExecutorAdapter,
  type PageExecutorResult,
  type ParagraphNode,
  type PlacedBox,
  type PlacedFloatingGraphicBox,
  type PlacedFootnoteColumnBox,
  type PlacedFootnoteContainerBox,
  type PlacedFootnoteItemBox,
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

// ============================================================================
// 1. JS 结构化续排断点层次 (`JsBreakToken`)
// ============================================================================

export class JsParagraphBreakToken implements PageBreakToken {
  readonly executorKind = 'js' as const;
  readonly node: ParagraphNode;
  readonly startCp: number;

  constructor(node: ParagraphNode, startCp: number) {
    this.node = node;
    this.startCp = startCp;
  }

  get innermostNode(): AnyModelNode {
    return this.node;
  }
  get currentChild(): AnyModelNode {
    return this.node;
  }
  get innerBreak(): null {
    return null;
  }

  equals(other: PageBreakToken | null): boolean {
    return (
      other instanceof JsParagraphBreakToken &&
      this.node.id === other.node.id &&
      this.startCp === other.startCp
    );
  }

  containsMissingOrHiddenNodes(tree: DocumentTreeIndex): boolean {
    return tree.isNodeMissing(this.node) || tree.isNodeHidden(this.node);
  }
}

export interface CarriedTableSpanSpec {
  colIndex: number;
  masterCell: TableCellNode;
  colSpan: number;
  remainingRows: number;
  innerBreak: JsTrackBreakToken | null;
}

export class JsTableBreakToken implements PageBreakToken {
  readonly executorKind = 'js' as const;
  readonly node: TableNode;
  readonly nextRowIndex: number;
  readonly rowCellBreaks: ReadonlyArray<JsTrackBreakToken | null> | null;
  readonly carriedSpans: ReadonlyArray<CarriedTableSpanSpec>;
  readonly hasCommittedDataRow: boolean;

  constructor(
    node: TableNode,
    nextRowIndex: number,
    rowCellBreaks: ReadonlyArray<JsTrackBreakToken | null> | null,
    carriedSpans: ReadonlyArray<CarriedTableSpanSpec>,
    hasCommittedDataRow: boolean,
  ) {
    this.node = node;
    this.nextRowIndex = nextRowIndex;
    this.rowCellBreaks = rowCellBreaks;
    this.carriedSpans = carriedSpans;
    this.hasCommittedDataRow = hasCommittedDataRow;
  }

  get innermostNode(): AnyModelNode {
    if (this.rowCellBreaks) {
      for (const cb of this.rowCellBreaks) {
        if (cb) return cb.innermostNode;
      }
    }
    return this.node.rows[this.nextRowIndex] ?? this.node;
  }

  get currentChild(): AnyModelNode | null {
    return this.node.rows[this.nextRowIndex] ?? null;
  }

  get innerBreak(): PageBreakToken | null {
    return null;
  }

  equals(other: PageBreakToken | null): boolean {
    if (!(other instanceof JsTableBreakToken)) return false;
    if (
      this.node.id !== other.node.id ||
      this.nextRowIndex !== other.nextRowIndex ||
      this.hasCommittedDataRow !== other.hasCommittedDataRow ||
      this.carriedSpans.length !== other.carriedSpans.length
    ) {
      return false;
    }
    if ((this.rowCellBreaks === null) !== (other.rowCellBreaks === null)) return false;
    if (this.rowCellBreaks && other.rowCellBreaks) {
      if (this.rowCellBreaks.length !== other.rowCellBreaks.length) return false;
      for (let i = 0; i < this.rowCellBreaks.length; i++) {
        const a = this.rowCellBreaks[i];
        const b = other.rowCellBreaks[i];
        if (a === null ? b !== null : !a.equals(b)) return false;
      }
    }
    for (let i = 0; i < this.carriedSpans.length; i++) {
      const a = this.carriedSpans[i];
      const b = other.carriedSpans[i];
      if (
        a.colIndex !== b.colIndex ||
        a.masterCell.id !== b.masterCell.id ||
        a.remainingRows !== b.remainingRows ||
        (a.innerBreak === null ? b.innerBreak !== null : !a.innerBreak.equals(b.innerBreak))
      ) {
        return false;
      }
    }
    return true;
  }

  containsMissingOrHiddenNodes(tree: DocumentTreeIndex): boolean {
    if (tree.isNodeMissing(this.node) || tree.isNodeHidden(this.node)) return true;
    const row = this.node.rows[this.nextRowIndex];
    if (row && (tree.isNodeMissing(row) || tree.isNodeHidden(row))) return true;
    if (this.rowCellBreaks) {
      for (const cb of this.rowCellBreaks) {
        if (cb && cb.containsMissingOrHiddenNodes(tree)) return true;
      }
    }
    for (const sp of this.carriedSpans) {
      if (tree.isNodeMissing(sp.masterCell) || sp.innerBreak?.containsMissingOrHiddenNodes(tree)) {
        return true;
      }
    }
    return false;
  }
}

export class JsTrackBreakToken implements PageBreakToken {
  readonly executorKind = 'js' as const;
  readonly containerNode: AnyModelNode;
  readonly currentBlock: BlockNode;
  readonly blockBreak: JsParagraphBreakToken | JsTableBreakToken | null;

  constructor(
    containerNode: AnyModelNode,
    currentBlock: BlockNode,
    blockBreak: JsParagraphBreakToken | JsTableBreakToken | null,
  ) {
    this.containerNode = containerNode;
    this.currentBlock = currentBlock;
    this.blockBreak = blockBreak;
  }

  get innermostNode(): AnyModelNode {
    return this.blockBreak ? this.blockBreak.innermostNode : this.currentBlock;
  }
  get currentChild(): AnyModelNode {
    return this.currentBlock;
  }
  get innerBreak(): PageBreakToken | null {
    return this.blockBreak;
  }

  equals(other: PageBreakToken | null): boolean {
    if (!(other instanceof JsTrackBreakToken)) return false;
    if (this.containerNode.id !== other.containerNode.id || this.currentBlock.id !== other.currentBlock.id) {
      return false;
    }
    return this.blockBreak === null ? other.blockBreak === null : this.blockBreak.equals(other.blockBreak);
  }

  containsMissingOrHiddenNodes(tree: DocumentTreeIndex): boolean {
    if (tree.isNodeMissing(this.containerNode) || tree.isNodeMissing(this.currentBlock) || tree.isNodeHidden(this.currentBlock)) {
      return true;
    }
    return this.blockBreak ? this.blockBreak.containsMissingOrHiddenNodes(tree) : false;
  }
}

export class JsSectionBreakToken implements PageBreakToken {
  readonly executorKind = 'js' as const;
  readonly section: SectionNode;
  readonly trackBreak: JsTrackBreakToken;

  constructor(section: SectionNode, trackBreak: JsTrackBreakToken) {
    this.section = section;
    this.trackBreak = trackBreak;
  }

  get innermostNode(): AnyModelNode {
    return this.trackBreak.innermostNode;
  }
  get currentChild(): AnyModelNode {
    return this.trackBreak.currentChild;
  }
  get innerBreak(): PageBreakToken {
    return this.trackBreak;
  }

  equals(other: PageBreakToken | null): boolean {
    return (
      other instanceof JsSectionBreakToken &&
      this.section.id === other.section.id &&
      this.trackBreak.equals(other.trackBreak)
    );
  }

  containsMissingOrHiddenNodes(tree: DocumentTreeIndex): boolean {
    return tree.isNodeMissing(this.section) || this.trackBreak.containsMissingOrHiddenNodes(tree);
  }
}

export class JsPageBreakToken implements PageBreakToken {
  readonly executorKind = 'js' as const;
  readonly section: SectionNode;
  readonly sectionBreak: JsSectionBreakToken | null;
  readonly nextPageNumber: number;
  readonly nextLineNumber: number | undefined;
  readonly nextFootnoteNumber: number;

  constructor(
    section: SectionNode,
    sectionBreak: JsSectionBreakToken | null,
    nextPageNumber: number,
    nextLineNumber: number | undefined,
    nextFootnoteNumber: number,
  ) {
    this.section = section;
    this.sectionBreak = sectionBreak;
    this.nextPageNumber = nextPageNumber;
    this.nextLineNumber = nextLineNumber;
    this.nextFootnoteNumber = nextFootnoteNumber;
  }

  get innermostNode(): AnyModelNode {
    return this.sectionBreak ? this.sectionBreak.innermostNode : this.section;
  }
  get currentChild(): AnyModelNode {
    return this.section;
  }
  get innerBreak(): PageBreakToken | null {
    return this.sectionBreak;
  }

  equals(other: PageBreakToken | null): boolean {
    if (!(other instanceof JsPageBreakToken)) return false;
    if (
      this.section.id !== other.section.id ||
      this.nextPageNumber !== other.nextPageNumber ||
      this.nextLineNumber !== other.nextLineNumber ||
      this.nextFootnoteNumber !== other.nextFootnoteNumber
    ) {
      return false;
    }
    return this.sectionBreak === null ? other.sectionBreak === null : this.sectionBreak.equals(other.sectionBreak);
  }

  containsMissingOrHiddenNodes(tree: DocumentTreeIndex): boolean {
    if (tree.isNodeMissing(this.section)) return true;
    return this.sectionBreak ? this.sectionBreak.containsMissingOrHiddenNodes(tree) : false;
  }
}

// ============================================================================
// 2. 子任务结果与 `KL` 记忆化缓存条目
// ============================================================================

type SubTaskResult<T extends PlacedBox> =
  | { kind: 0; box: T; fromCache: boolean; nextLineNumber?: number }
  | { kind: 1; extraDeps: AnyModelNode[] } // NoFit
  | { kind: 2 }; // Yield (budget expired)

interface MemoizedSubBoxEntry {
  box: PlacedBox;
  columnWidth: number;
  availableHeight: number;
  forceBreak: boolean;
  allowPageBreakBefore: boolean;
  isFollowedByContinuousSection: boolean;
  lineNumStart: number | undefined;
  lineNumCountBy: number;
  nextLineNumber: number | undefined;
  fieldCtx: PageDynamicFieldContext;
}

interface SubFormatParams {
  forceBreak: boolean; // RC
  allowPageBreakBefore: boolean; // oVb
  isFollowedByContinuousSection: boolean; // !bpd
  lineNumStart: number | undefined; // Hw
  lineNumCountBy: number; // bFb
  lineNumDistancePx: number; // cFb
  fieldCtx: PageDynamicFieldContext;
}

function sumEdgeFlags(edges: readonly BoxEdge[]): FieldDependencyFlags {
  let flags = EMPTY_FIELD_FLAGS;
  for (const e of edges) flags = mergeFieldFlags(flags, e.box.fieldFlags);
  return flags;
}

function inspectParagraphFieldFlags(
  para: ParagraphNode,
  startCp: number,
  endCp: number,
  isParaEnd: boolean,
): FieldDependencyFlags {
  const fields = para.readerProps.fields;
  if (!fields || fields.length === 0) return EMPTY_FIELD_FLAGS;
  let usesPageNumber = false;
  let usesPageCount = false;
  let usesFootnoteLink = false;
  let usesFootnoteMark = false;
  for (const f of fields) {
    if (f.cp < startCp) continue;
    if (!isParaEnd && f.cp >= endCp) continue;
    if (f.type === 0) usesPageNumber = true;
    else if (f.type === 1) usesPageCount = true;
    else if (f.type === 2) usesFootnoteLink = true;
    else if (f.type === 3) usesFootnoteMark = true;
  }
  if (!usesPageNumber && !usesPageCount && !usesFootnoteLink && !usesFootnoteMark) {
    return EMPTY_FIELD_FLAGS;
  }
  return { usesPageNumber, usesPageCount, usesFootnoteLink, usesFootnoteMark };
}

// ============================================================================
// 3. `JsPageExecutor` 主体（还原 `edc` + 全部子层 Task）
// ============================================================================

export class JsPageExecutor implements PageExecutorAdapter {
  readonly executorName = 'js' as const;
  private readonly tree: DocumentTreeIndex;
  private readonly lineEngine: LineCoreEngine;

  /** 页级断点桶缓存与节点反查索引（对齐 `uik` / `edc` 存储）。 */
  private readonly pagesByEnterNodeKey = new Map<number | null, Set<PlacedPageBox>>();
  private readonly pagesByVisibleNodeId = new Map<number, Set<PlacedPageBox>>();
  private readonly pagesByExtraDepNodeId = new Map<number, Set<PlacedPageBox>>();

  /** `KL` 子盒（Paragraph / Table / Track / Section / Header / Footer）记忆化缓存：按 `node.id` 分桶。 */
  private readonly subBoxCacheByNodeId = new Map<number, MemoizedSubBoxEntry[]>();

  constructor(tree: DocumentTreeIndex, lineEngine: LineCoreEngine) {
    this.tree = tree;
    this.lineEngine = lineEngine;
  }

  // --------------------------------------------------------------------------
  // PageExecutorAdapter 生命周期与增量缓存接口
  // --------------------------------------------------------------------------

  private findCachedPage(
    incomingBreak: JsPageBreakToken | null,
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
    _isIdlePass: boolean,
  ): PageExecutorResult {
    const jsBreak = incomingBreak as JsPageBreakToken | null;
    const cached = this.findCachedPage(jsBreak, totalPagesVariant);
    if (cached) {
      return { kind: 0, box: cached, fromCache: true };
    }
    if (!budget.hasRemainingTime) {
      return { kind: 1, needsMeasurement: false, pendingParagraphs: [] };
    }

    const res = this.executePageTask(jsBreak, budget, Math.max(1, totalPagesVariant));
    if (res.kind === 2) {
      return { kind: 1, needsMeasurement: false, pendingParagraphs: [] };
    }
    if (res.kind === 1) {
      throw new Error('JsPageExecutor: page task failed to make forward progress even under forceBreak=true');
    }
    return { kind: 0, box: res.box, fromCache: res.fromCache };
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
    if (node.kind === ModelNodeKind.Paragraph) {
      this.lineEngine.invalidateParagraph(node.id);
    }

    // 沿祖先链清除/标脏 KL 子盒记忆化缓存
    let cur: AnyModelNode | null = node;
    while (cur) {
      const entries = this.subBoxCacheByNodeId.get(cur.id);
      if (entries) {
        for (const e of entries) e.box.isDirty = true;
        this.subBoxCacheByNodeId.delete(cur.id);
      }
      cur = this.tree.getParent(cur);
    }

    // 同时检查 extraDependencies 命中了该节点的缓存子盒
    for (const [key, list] of this.subBoxCacheByNodeId.entries()) {
      const kept = list.filter((entry) => {
        const hitExtra = entry.box.extraDependencies.some((d) => d.id === node.id);
        if (hitExtra) entry.box.isDirty = true;
        return !hitExtra && !entry.box.isDirty;
      });
      if (kept.length === 0) this.subBoxCacheByNodeId.delete(key);
      else if (kept.length !== list.length) this.subBoxCacheByNodeId.set(key, kept);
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
    this.pagesByEnterNodeKey.clear();
    this.pagesByVisibleNodeId.clear();
    this.pagesByExtraDepNodeId.clear();
    this.subBoxCacheByNodeId.clear();
  }

  findPagesContainingPosition(node: AnyModelNode, cp?: number): PlacedPageBox[] {
    const candidates = this.pagesByVisibleNodeId.get(node.id);
    if (!candidates) return [];
    const out: PlacedPageBox[] = [];
    for (const p of candidates) {
      if (boxContainsNodePosition(p, node, cp)) out.push(p);
    }
    return out;
  }

  canResumeFromDirtyBreak(breakToken: PageBreakToken | null): boolean {
    if (breakToken === null) return true;
    if (breakToken.executorKind !== 'js') return false;
    return !breakToken.containsMissingOrHiddenNodes(this.tree);
  }

  isBreakInvalid(breakToken: PageBreakToken | null): boolean {
    if (breakToken === null) return false;
    return breakToken.containsMissingOrHiddenNodes(this.tree);
  }

  dispose(): void {
    this.resetAll();
  }

  // --------------------------------------------------------------------------
  // `KL` 子盒缓存查询与写入 (`sR.matches` + `IPb` + `PGe`)
  // --------------------------------------------------------------------------

  private lookupMemoizedSubBox<T extends PlacedBox>(
    kind: PlacedBoxKind,
    node: AnyModelNode,
    enterBreak: PageBreakToken | null,
    columnWidth: number,
    availableHeight: number,
    params: SubFormatParams,
  ): MemoizedSubBoxEntry | null {
    const list = this.subBoxCacheByNodeId.get(node.id);
    if (!list) return null;
    for (const entry of list) {
      const box = entry.box;
      if (box.isDirty || box.kind !== kind) continue;
      if (this.isBreakInvalid(box.outgoingBreak)) continue;
      if (
        entry.forceBreak !== params.forceBreak ||
        entry.allowPageBreakBefore !== params.allowPageBreakBefore ||
        entry.isFollowedByContinuousSection !== params.isFollowedByContinuousSection ||
        entry.lineNumStart !== params.lineNumStart ||
        entry.lineNumCountBy !== params.lineNumCountBy
      ) {
        continue;
      }
      if (Math.abs(entry.columnWidth - columnWidth) > 0.01) continue;
      const heightMatches =
        box.minReusableHeightPx < INFINITE_HEIGHT_PX
          ? box.minReusableHeightPx <= availableHeight + 0.01
          : Math.abs(entry.availableHeight - availableHeight) <= 0.01;
      if (!heightMatches) continue;

      const enterMatches =
        enterBreak === null ? box.enterBreak === null : enterBreak.equals(box.enterBreak);
      if (!enterMatches) continue;

      const flags = box.fieldFlags;
      if (
        flags.usesPageNumber &&
        (entry.fieldCtx.pageNumber !== params.fieldCtx.pageNumber ||
          entry.fieldCtx.pageNumberFormat !== params.fieldCtx.pageNumberFormat)
      ) {
        continue;
      }
      if (flags.usesPageCount && entry.fieldCtx.totalPages !== params.fieldCtx.totalPages) {
        continue;
      }
      if (flags.usesFootnoteMark && entry.fieldCtx.activeFootnoteMark !== params.fieldCtx.activeFootnoteMark) {
        continue;
      }
      if (flags.usesFootnoteLink && entry.fieldCtx.footnoteMarks !== params.fieldCtx.footnoteMarks) {
        let sameMarks = true;
        if (!entry.fieldCtx.footnoteMarks || !params.fieldCtx.footnoteMarks) {
          sameMarks = false;
        } else {
          for (const [fnId, mk] of entry.fieldCtx.footnoteMarks.entries()) {
            if (params.fieldCtx.footnoteMarks.get(fnId) !== mk) {
              sameMarks = false;
              break;
            }
          }
        }
        if (!sameMarks) continue;
      }
      return entry as MemoizedSubBoxEntry & { box: T };
    }
    return null;
  }

  private storeMemoizedSubBox(
    entry: MemoizedSubBoxEntry,
  ): void {
    let list = this.subBoxCacheByNodeId.get(entry.box.node.id);
    if (!list) {
      list = [];
      this.subBoxCacheByNodeId.set(entry.box.node.id, list);
    }
    if (list.length >= 16) list.shift();
    list.push(entry);
  }

  // --------------------------------------------------------------------------
  // 4. 页任务 (`Noi` + `sPb`)
  // --------------------------------------------------------------------------

  private executePageTask(
    enterBreak: JsPageBreakToken | null,
    budget: LayoutTimeBudget,
    totalPagesVariant: number,
  ): SubTaskResult<PlacedPageBox> {
    const sections = this.tree.root.sections;
    if (sections.length === 0) {
      throw new Error('JsPageExecutor: document has no sections');
    }

    const startSection: SectionNode = enterBreak ? enterBreak.section : sections[0];
    const isSectionStart = enterBreak === null || enterBreak.sectionBreak === null;
    const pageNumber =
      (isSectionStart && startSection.pageNumberStart !== null && startSection.pageNumberStart !== undefined
        ? startSection.pageNumberStart
        : undefined) ??
      enterBreak?.nextPageNumber ??
      1;

    const fnProps = startSection.footnoteProps;
    const fnStartDefault = fnProps?.startNumber ?? this.tree.model.meta.footnoteStartNumber ?? 1;
    const fnRestart = fnProps?.restartRule ?? this.tree.model.meta.footnoteRestartRule ?? 'continuous';
    let enterFootnoteNum: number;
    if (fnRestart === 'eachPage') {
      enterFootnoteNum = fnStartDefault;
    } else if (fnRestart === 'eachSection') {
      enterFootnoteNum = isSectionStart ? fnStartDefault : (enterBreak?.nextFootnoteNumber ?? fnStartDefault);
    } else {
      enterFootnoteNum = enterBreak === null ? fnStartDefault : enterBreak.nextFootnoteNumber;
    }

    const baseFieldCtx: PageDynamicFieldContext = {
      pageNumber,
      pageNumberFormat: startSection.pageNumberFormat,
      totalPages: totalPagesVariant,
    };

    // 页眉页脚三槽选择（0=首页, 1=偶页, 2=奇页）与 40% 页高上限强制测量
    const slot: 0 | 1 | 2 = isSectionStart && startSection.differentFirstPage ? 0 : pageNumber % 2 === 0 ? 1 : 2;
    const hdrNode = this.tree.resolveHeaderFooter(startSection, true, slot);
    const ftrNode = this.tree.resolveHeaderFooter(startSection, false, slot);
    const maxHfHeightPx = startSection.pageHeightPx * 0.4;

    let hdrBox: PlacedHeaderFooterBox | null = null;
    if (hdrNode) {
      const hdrRes = this.formatHeaderFooter(hdrNode, true, startSection.bodyWidthPx, maxHfHeightPx, baseFieldCtx, budget);
      if (hdrRes.kind === 2) return { kind: 2 };
      if (hdrRes.kind === 0) hdrBox = hdrRes.box;
    }

    let ftrBox: PlacedHeaderFooterBox | null = null;
    if (ftrNode) {
      const ftrRes = this.formatHeaderFooter(ftrNode, false, startSection.bodyWidthPx, maxHfHeightPx, baseFieldCtx, budget);
      if (ftrRes.kind === 2) return { kind: 2 };
      if (ftrRes.kind === 0) ftrBox = ftrRes.box;
    }

    // 先以 forceBreak=false 排正文与脚注；仅当返回 NoFit 时升级为 forceBreak=true 重试（对应 Noi）
    let bodyRes = this.composePageBodyAndFootnotes(
      startSection,
      enterBreak,
      pageNumber,
      enterFootnoteNum,
      hdrBox,
      ftrBox,
      baseFieldCtx,
      false,
      [],
      budget,
    );
    if (bodyRes.kind === 1) {
      bodyRes = this.composePageBodyAndFootnotes(
        startSection,
        enterBreak,
        pageNumber,
        enterFootnoteNum,
        hdrBox,
        ftrBox,
        baseFieldCtx,
        true,
        bodyRes.extraDeps,
        budget,
      );
    }
    return bodyRes;
  }

  private formatHeaderFooter(
    node: HeaderFooterNode,
    isHeader: boolean,
    widthPx: number,
    maxHeightPx: number,
    fieldCtx: PageDynamicFieldContext,
    budget: LayoutTimeBudget,
  ): SubTaskResult<PlacedHeaderFooterBox> {
    const params: SubFormatParams = {
      forceBreak: true,
      allowPageBreakBefore: false,
      isFollowedByContinuousSection: false,
      lineNumStart: undefined,
      lineNumCountBy: 0,
      lineNumDistancePx: 0,
      fieldCtx,
    };
    const kind = isHeader ? PlacedBoxKind.Header : PlacedBoxKind.Footer;
    const hit = this.lookupMemoizedSubBox<PlacedHeaderFooterBox>(kind, node, null, widthPx, maxHeightPx, params);
    if (hit) {
      return { kind: 0, box: hit.box as PlacedHeaderFooterBox, fromCache: true };
    }

    const trackRes = this.formatTrack(node, node.children, null, widthPx, maxHeightPx, params, budget);
    if (trackRes.kind !== 0) return trackRes;

    const hfBox: PlacedHeaderFooterBox = {
      boxId: allocPlacedBoxId(isHeader ? 'js-header' : 'js-footer'),
      kind,
      node,
      size: { nf: widthPx, Qd: trackRes.box.size.Qd },
      enterBreak: null,
      outgoingBreak: null,
      exitReason: BlockExitReason.Normal,
      fieldFlags: trackRes.box.fieldFlags,
      extraDependencies: trackRes.box.extraDependencies,
      minReusableHeightPx: trackRes.box.outgoingBreak === null ? trackRes.box.size.Qd : INFINITE_HEIGHT_PX,
      isDirty: false,
      children: [{ position: { u: 0, v: 0 }, box: trackRes.box }],
      fieldContext: fieldCtx,
    };
    this.storeMemoizedSubBox({
      box: hfBox,
      columnWidth: widthPx,
      availableHeight: maxHeightPx,
      forceBreak: true,
      allowPageBreakBefore: false,
      isFollowedByContinuousSection: false,
      lineNumStart: undefined,
      lineNumCountBy: 0,
      nextLineNumber: undefined,
      fieldCtx,
    });
    return { kind: 0, box: hfBox, fromCache: false };
  }

  // --------------------------------------------------------------------------
  // 5. 页内正文 + 脚注 16px 二分预算协商 (`sPb` + `W6b` + `tPb` + `oPb` + `C6b`)
  // --------------------------------------------------------------------------

  private composePageBodyAndFootnotes(
    startSection: SectionNode,
    enterBreak: JsPageBreakToken | null,
    pageNumber: number,
    enterFootnoteNum: number,
    hdrBox: PlacedHeaderFooterBox | null,
    ftrBox: PlacedHeaderFooterBox | null,
    baseFieldCtx: PageDynamicFieldContext,
    forceBreak: boolean,
    priorExtraDeps: AnyModelNode[],
    budget: LayoutTimeBudget,
  ): SubTaskResult<PlacedPageBox> {
    const topPx = Math.max(
      startSection.bodyOriginYPx,
      hdrBox ? startSection.headerDistancePx + hdrBox.size.Qd : 0,
    );
    let ftrTopPx = ftrBox
      ? startSection.pageHeightPx - startSection.footerDistancePx - ftrBox.size.Qd
      : startSection.bodyOriginYPx + startSection.bodyHeightPx;
    const availBodyHeightPx = Math.max(
      0,
      Math.min(
        startSection.bodyOriginYPx + startSection.bodyHeightPx,
        ftrBox ? ftrTopPx : startSection.pageHeightPx,
      ) - topPx,
    );

    // 调 W6b：先排全高，存在脚注且正文+脚注超限时以 16px 步长二分削减正文高度预算
    const negotiated = this.negotiateFootnotesWithBody(
      startSection,
      enterBreak,
      pageNumber,
      enterFootnoteNum,
      topPx,
      availBodyHeightPx,
      baseFieldCtx,
      forceBreak,
      budget,
    );
    if (negotiated.kind !== 0) return negotiated;

    const chosen = negotiated.attempt;
    const extraDeps = [...priorExtraDeps, ...chosen.extraDeps, ...negotiated.negotiationDeps];

    const totalUsedHeightPx = chosen.bodyHeightPx + chosen.totalFootnoteHeightPx;
    const overflowPx = Math.max(0, totalUsedHeightPx - availBodyHeightPx);
    ftrTopPx += overflowPx;

    const pageChildren: BoxEdge[] = [];
    if (hdrBox) {
      pageChildren.push({
        position: { u: startSection.bodyOriginXPx, v: startSection.headerDistancePx },
        box: hdrBox,
      });
    }
    for (const secEdge of chosen.sectionEdges) {
      pageChildren.push(secEdge);
    }

    if (chosen.separatorBox || chosen.footnoteBox) {
      const fnPos = startSection.footnoteProps?.position ?? this.tree.model.meta.footnotePosition ?? 1;
      let fnCursorY =
        fnPos === 1 ? ftrTopPx - chosen.totalFootnoteHeightPx : topPx + chosen.bodyHeightPx;
      if (chosen.separatorBox) {
        pageChildren.push({
          position: { u: startSection.bodyOriginXPx, v: fnCursorY },
          box: chosen.separatorBox,
        });
        fnCursorY += chosen.separatorBox.size.Qd;
      }
      if (chosen.footnoteBox) {
        pageChildren.push({
          position: { u: startSection.bodyOriginXPx, v: fnCursorY },
          box: chosen.footnoteBox,
        });
      }
    }

    if (ftrBox) {
      pageChildren.push({
        position: { u: startSection.bodyOriginXPx, v: ftrTopPx },
        box: ftrBox,
      });
    }

    // 收集页内全部已放置首片段落的浮动图片/形状盒（对应 kTb）
    const floatingEdges = this.collectFloatingGraphicsForPage(chosen.sectionEdges);
    for (const flEdge of floatingEdges) {
      pageChildren.push(flEdge);
    }

    const fieldFlags = sumEdgeFlags(pageChildren);
    const specifiedSize = { nf: startSection.pageWidthPx, Qd: startSection.pageHeightPx };
    const actualSize = { nf: startSection.pageWidthPx, Qd: startSection.pageHeightPx + overflowPx };

    const pageBox: PlacedPageBox = {
      boxId: allocPlacedBoxId('js-page'),
      kind: PlacedBoxKind.Page,
      node: this.tree.root,
      physicalPageNumber: pageNumber,
      pageNumber,
      pageNumberFormat: startSection.pageNumberFormat,
      totalPagesVariant: fieldFlags.usesPageCount ? baseFieldCtx.totalPages : null,
      size: actualSize,
      specifiedPageSize: specifiedSize,
      bodyRect: {
        origin: { u: startSection.bodyOriginXPx, v: topPx },
        size: { nf: startSection.bodyWidthPx, Qd: availBodyHeightPx },
      },
      enterBreak,
      outgoingBreak: chosen.outgoingPageBreak,
      exitReason: BlockExitReason.Normal,
      fieldFlags,
      extraDependencies: extraDeps,
      minReusableHeightPx: 0,
      isDirty: false,
      children: pageChildren,
      ownerWrapper: null,
    };

    return { kind: 0, box: pageBox, fromCache: false };
  }

  private negotiateFootnotesWithBody(
    startSection: SectionNode,
    enterBreak: JsPageBreakToken | null,
    pageNumber: number,
    enterFootnoteNum: number,
    bodyTopPx: number,
    fullBodyHeightPx: number,
    baseFieldCtx: PageDynamicFieldContext,
    forceBreak: boolean,
    budget: LayoutTimeBudget,
  ):
    | { kind: 0; attempt: ComposedBodyAndNotesAttempt; negotiationDeps: AnyModelNode[] }
    | { kind: 1; extraDeps: AnyModelNode[] }
    | { kind: 2 } {
    const initial = this.composeSectionsAndMeasureFootnotes(
      startSection,
      enterBreak,
      pageNumber,
      enterFootnoteNum,
      bodyTopPx,
      fullBodyHeightPx,
      0,
      baseFieldCtx,
      forceBreak,
      budget,
    );
    if (initial.kind !== 0) return initial;

    const firstAttempt = initial.attempt;
    if (
      firstAttempt.totalFootnoteHeightPx === 0 ||
      firstAttempt.bodyHeightPx + firstAttempt.totalFootnoteHeightPx <= fullBodyHeightPx
    ) {
      return { kind: 0, attempt: firstAttempt, negotiationDeps: [] };
    }

    // W6b: 16px 粒度二分搜索最大可容纳正文限高 mid
    let low = 0;
    let high = Math.floor(fullBodyHeightPx / 16) * 16;
    let bestFit: ComposedBodyAndNotesAttempt | null = null;
    let bestOverflow: ComposedBodyAndNotesAttempt | null = null;

    while (high - low > 16) {
      if (!budget.hasRemainingTime) return { kind: 2 };
      const mid = 16 * Math.floor((low + (high - low) / 2) / 16);
      const reduceBy = fullBodyHeightPx - mid;
      const probe = this.composeSectionsAndMeasureFootnotes(
        startSection,
        enterBreak,
        pageNumber,
        enterFootnoteNum,
        bodyTopPx,
        fullBodyHeightPx,
        reduceBy,
        baseFieldCtx,
        forceBreak,
        budget,
      );
      if (probe.kind === 2) return { kind: 2 };
      if (probe.kind === 1) {
        low = mid;
        continue;
      }
      const cand = probe.attempt;
      if (cand.bodyHeightPx + cand.totalFootnoteHeightPx > fullBodyHeightPx) {
        high = mid;
        bestOverflow = cand;
      } else {
        low = mid;
        bestFit = cand;
      }
    }

    const negotiationDeps: AnyModelNode[] = [...firstAttempt.extraDeps];
    for (const edge of firstAttempt.sectionEdges) {
      walkPlacedBoxes(edge.box, (b) => negotiationDeps.push(b.node));
    }

    return {
      kind: 0,
      attempt: bestFit ?? bestOverflow ?? firstAttempt,
      negotiationDeps,
    };
  }

  private composeSectionsAndMeasureFootnotes(
    startSection: SectionNode,
    enterBreak: JsPageBreakToken | null,
    pageNumber: number,
    enterFootnoteNum: number,
    bodyTopPx: number,
    fullBodyHeightPx: number,
    reduceByPx: number,
    baseFieldCtx: PageDynamicFieldContext,
    forceBreak: boolean,
    budget: LayoutTimeBudget,
  ):
    | { kind: 0; attempt: ComposedBodyAndNotesAttempt }
    | { kind: 1; extraDeps: AnyModelNode[] }
    | { kind: 2 } {
    let remainingHeightPx = Math.max(0, fullBodyHeightPx - reduceByPx);
    let curSection: SectionNode | null = startSection;
    let curSecBreak: JsSectionBreakToken | null = enterBreak?.sectionBreak ?? null;
    let curLineNum: number | undefined = enterBreak?.nextLineNumber;
    let curPageNumber = pageNumber;

    const sectionEdges: BoxEdge<PlacedSectionBox>[] = [];
    const extraDeps: AnyModelNode[] = [];
    let stackedBodyHeightPx = 0;
    let outgoingPageBreak: JsPageBreakToken | null = null;

    // 预构造当前页脚注编号映射（扫一遍从当前位置起的脚注链接以便正文上标序号一致）
    const footnoteMarksMap = this.precomputeFootnoteMarksFromSection(
      startSection,
      enterBreak,
      enterFootnoteNum,
    );
    const bodyFieldCtx: PageDynamicFieldContext = {
      ...baseFieldCtx,
      footnoteMarks: footnoteMarksMap,
    };

    while (curSection !== null) {
      if (!budget.hasRemainingTime) return { kind: 2 };
      const nextSection = this.tree.getNextSibling(this.tree.root, curSection) as SectionNode | null;
      const isFollowedByContinuous = nextSection !== null && nextSection.breakCode === 0;

      // 行号起点决议（UQb）：0=关闭, 1=每页重启, 2=每节重启, 3=全文连续
      const lnSpec = curSection.lineNumbering;
      let secLineStart: number | undefined;
      if (lnSpec.mode === 0 || lnSpec.countBy <= 0) {
        secLineStart = undefined;
      } else if (lnSpec.mode === 1) {
        secLineStart = sectionEdges.length === 0 ? lnSpec.start : (curLineNum ?? lnSpec.start);
      } else if (lnSpec.mode === 2) {
        secLineStart = curSecBreak === null ? lnSpec.start : (curLineNum ?? lnSpec.start);
      } else {
        secLineStart = curLineNum ?? lnSpec.start;
      }

      const secParams: SubFormatParams = {
        forceBreak: forceBreak && sectionEdges.length === 0,
        allowPageBreakBefore: sectionEdges.length > 0,
        isFollowedByContinuousSection: isFollowedByContinuous,
        lineNumStart: secLineStart,
        lineNumCountBy: lnSpec.mode !== 0 ? lnSpec.countBy : 0,
        lineNumDistancePx: lnSpec.distancePx,
        fieldCtx: bodyFieldCtx,
      };

      const secRes = this.formatSection(curSection, curSecBreak, remainingHeightPx, secParams, budget);
      if (secRes.kind === 2) return { kind: 2 };
      if (secRes.kind === 1) {
        extraDeps.push(...secRes.extraDeps);
        if (sectionEdges.length === 0) {
          return { kind: 1, extraDeps };
        }
        outgoingPageBreak = new JsPageBreakToken(
          curSection,
          curSecBreak,
          curPageNumber + 1,
          curLineNum,
          enterFootnoteNum,
        );
        break;
      }

      const secBox = secRes.box;
      sectionEdges.push({
        position: { u: curSection.bodyOriginXPx, v: bodyTopPx + stackedBodyHeightPx },
        box: secBox,
      });
      stackedBodyHeightPx += secBox.size.Qd;
      remainingHeightPx = Math.max(0, remainingHeightPx - secBox.size.Qd);
      curLineNum = secRes.nextLineNumber;
      extraDeps.push(...secBox.extraDependencies);

      if (secBox.outgoingBreak !== null) {
        outgoingPageBreak = new JsPageBreakToken(
          curSection,
          secBox.outgoingBreak as JsSectionBreakToken,
          curPageNumber + 1,
          curLineNum,
          enterFootnoteNum,
        );
        break;
      }

      if (nextSection === null) {
        outgoingPageBreak = null;
        break;
      }

      const exhausted = remainingHeightPx <= 0.5 || secBox.exitReason === BlockExitReason.ManualPageBreak;
      if (!isFollowedByContinuous || exhausted) {
        const nextPgNum =
          nextSection.pageNumberStart !== null && nextSection.pageNumberStart !== undefined
            ? nextSection.pageNumberStart
            : curPageNumber + 1;
        outgoingPageBreak = new JsPageBreakToken(nextSection, null, nextPgNum, curLineNum, enterFootnoteNum);
        break;
      }

      // 同页继续堆叠下一连续分节！
      curSection = nextSection;
      curSecBreak = null;
    }

    // tPb：收集本页已放置正文中出现的全部脚注引用（type === 2）
    const placedRefs = this.collectPlacedFootnoteRefs(sectionEdges);
    let separatorBox: PlacedFootnoteContainerBox | null = null;
    let footnoteBox: PlacedFootnoteContainerBox | null = null;
    let totalFootnoteHeightPx = 0;
    let nextFootnoteCounter = enterFootnoteNum;

    if (placedRefs.length > 0 && this.tree.footnotesById.size > 0) {
      const fnFormat =
        startSection.footnoteProps?.numberFormat ?? this.tree.model.meta.footnoteNumberFormat ?? 'decimal';
      const itemsToFormat: Array<{ story: FootnoteStoryNode; mark: string }> = [];
      for (const ref of placedRefs) {
        const story = this.tree.footnotesById.get(ref.footnoteId);
        if (!story) continue;
        let markText: string;
        if (ref.customMark && ref.displayMark) {
          markText = ref.displayMark;
        } else {
          markText = formatWordCounter(nextFootnoteCounter++, fnFormat);
        }
        itemsToFormat.push({ story, mark: markText });
      }

      if (itemsToFormat.length > 0) {
        if (this.tree.footnoteSeparator) {
          const sepRes = this.formatFootnoteContainer(
            [{ story: this.tree.footnoteSeparator, mark: '' }],
            startSection.bodyWidthPx,
            1,
            0,
            true,
            baseFieldCtx,
            budget,
          );
          if (sepRes.kind === 2) return { kind: 2 };
          if (sepRes.kind === 0) {
            separatorBox = sepRes.box;
            totalFootnoteHeightPx += separatorBox.size.Qd;
          }
        }
        const fnCols = Math.max(1, startSection.footnoteProps?.columns || 1);
        const fnRes = this.formatFootnoteContainer(
          itemsToFormat,
          startSection.bodyWidthPx,
          fnCols,
          startSection.columns.gapPx || 18,
          false,
          baseFieldCtx,
          budget,
        );
        if (fnRes.kind === 2) return { kind: 2 };
        if (fnRes.kind === 0) {
          footnoteBox = fnRes.box;
          totalFootnoteHeightPx += footnoteBox.size.Qd;
        }
      }
    }

    if (outgoingPageBreak && nextFootnoteCounter !== enterFootnoteNum) {
      outgoingPageBreak = new JsPageBreakToken(
        outgoingPageBreak.section,
        outgoingPageBreak.sectionBreak,
        outgoingPageBreak.nextPageNumber,
        outgoingPageBreak.nextLineNumber,
        nextFootnoteCounter,
      );
    }

    return {
      kind: 0,
      attempt: {
        sectionEdges,
        bodyHeightPx: stackedBodyHeightPx,
        separatorBox,
        footnoteBox,
        totalFootnoteHeightPx,
        outgoingPageBreak,
        extraDeps,
      },
    };
  }

  private precomputeFootnoteMarksFromSection(
    startSection: SectionNode,
    enterBreak: JsPageBreakToken | null,
    startCounter: number,
  ): Map<number, string> {
    const map = new Map<number, string>();
    if (this.tree.footnotesById.size === 0) return map;
    const fmt = startSection.footnoteProps?.numberFormat ?? this.tree.model.meta.footnoteNumberFormat ?? 'decimal';
    const startBlockId = enterBreak?.sectionBreak?.trackBreak.currentBlock.id ?? null;
    const startCp =
      enterBreak?.sectionBreak?.trackBreak.blockBreak instanceof JsParagraphBreakToken
        ? enterBreak.sectionBreak.trackBreak.blockBreak.startCp
        : 0;

    let seenStart = startBlockId === null;
    let counter = startCounter;

    const scanBlocks = (blocks: readonly BlockNode[]): void => {
      for (const b of blocks) {
        if (!seenStart && b.id === startBlockId) {
          seenStart = true;
        }
        if (b.kind === ModelNodeKind.Paragraph) {
          if (!seenStart) continue;
          const minCp = b.id === startBlockId ? startCp : 0;
          for (const f of b.readerProps.fields) {
            if (f.type === 2 && f.footnoteId !== undefined && f.cp >= minCp) {
              if (!map.has(f.footnoteId)) {
                const mark = f.customMark && f.displayMark ? f.displayMark : formatWordCounter(counter++, fmt);
                map.set(f.footnoteId, mark);
              }
            }
          }
        } else if (b.kind === ModelNodeKind.Table) {
          for (const r of b.rows) {
            for (const c of r.cells) {
              if (!c.isGhost) scanBlocks(c.children);
            }
          }
        }
      }
    };

    const sections = this.tree.root.sections;
    const secStartIdx = Math.max(0, sections.indexOf(startSection));
    for (let s = secStartIdx; s < sections.length && map.size < 64; s++) {
      scanBlocks(sections[s].children);
      if (s > secStartIdx && sections[s].breakCode !== 0) break;
    }
    return map;
  }

  private collectPlacedFootnoteRefs(
    sectionEdges: readonly BoxEdge<PlacedSectionBox>[],
  ): Array<{ footnoteId: number; customMark?: boolean; displayMark?: string }> {
    const refs: Array<{ footnoteId: number; customMark?: boolean; displayMark?: string }> = [];
    const seenIds = new Set<number>();
    for (const edge of sectionEdges) {
      walkPlacedBoxes(edge.box, (b) => {
        if (b.kind !== PlacedBoxKind.Paragraph) return;
        for (const f of b.node.readerProps.fields) {
          if (f.type !== 2 || f.footnoteId === undefined) continue;
          if (f.cp >= b.startCp && (b.isEndOfParagraph || f.cp < b.endCp)) {
            if (!seenIds.has(f.footnoteId)) {
              seenIds.add(f.footnoteId);
              refs.push({
                footnoteId: f.footnoteId,
                customMark: f.customMark,
                displayMark: f.displayMark,
              });
            }
          }
        }
      });
    }
    return refs;
  }

  private formatFootnoteContainer(
    items: ReadonlyArray<{ story: FootnoteStoryNode; mark: string }>,
    totalWidthPx: number,
    colCount: number,
    colGapPx: number,
    isSeparator: boolean,
    baseFieldCtx: PageDynamicFieldContext,
    budget: LayoutTimeBudget,
  ): SubTaskResult<PlacedFootnoteContainerBox> {
    const colWidthPx =
      colCount <= 1 ? totalWidthPx : Math.max(36, (totalWidthPx - colGapPx * (colCount - 1)) / colCount);
    const formattedItems: PlacedFootnoteItemBox[] = [];

    for (const item of items) {
      const itemFieldCtx: PageDynamicFieldContext = {
        ...baseFieldCtx,
        activeFootnoteMark: item.mark || undefined,
      };
      const params: SubFormatParams = {
        forceBreak: true,
        allowPageBreakBefore: false,
        isFollowedByContinuousSection: false,
        lineNumStart: undefined,
        lineNumCountBy: 0,
        lineNumDistancePx: 0,
        fieldCtx: itemFieldCtx,
      };
      const tkRes = this.formatTrack(
        item.story,
        item.story.children,
        null,
        colWidthPx,
        INFINITE_HEIGHT_PX,
        params,
        budget,
      );
      if (tkRes.kind !== 0) return tkRes;
      formattedItems.push({
        boxId: allocPlacedBoxId(isSeparator ? 'js-fn-sep-item' : 'js-fn-item'),
        kind: PlacedBoxKind.FootnoteItem,
        node: item.story,
        footnoteMark: item.mark,
        size: { nf: colWidthPx, Qd: tkRes.box.size.Qd },
        enterBreak: null,
        outgoingBreak: null,
        exitReason: BlockExitReason.Normal,
        fieldFlags: tkRes.box.fieldFlags,
        extraDependencies: tkRes.box.extraDependencies,
        minReusableHeightPx: tkRes.box.size.Qd,
        isDirty: false,
        children: [{ position: { u: 0, v: 0 }, box: tkRes.box }],
      });
    }

    // 多栏脚注按高度顺序均分到各栏（对应 C6b / uoi）
    const colEdges: BoxEdge<PlacedFootnoteColumnBox>[] = [];
    let maxColHeightPx = 0;
    const itemsPerCol = Math.max(1, Math.ceil(formattedItems.length / colCount));

    for (let c = 0; c < colCount; c++) {
      const slice = formattedItems.slice(c * itemsPerCol, (c + 1) * itemsPerCol);
      if (slice.length === 0) break;
      let y = 0;
      const fnEdges: BoxEdge<PlacedFootnoteItemBox>[] = [];
      for (const fnBox of slice) {
        fnEdges.push({ position: { u: 0, v: y }, box: fnBox });
        y += fnBox.size.Qd;
      }
      const colBox: PlacedFootnoteColumnBox = {
        boxId: allocPlacedBoxId('js-fn-col'),
        kind: PlacedBoxKind.FootnoteColumn,
        node: slice[0].node,
        size: { nf: colWidthPx, Qd: y },
        enterBreak: null,
        outgoingBreak: null,
        exitReason: BlockExitReason.Normal,
        fieldFlags: sumEdgeFlags(fnEdges),
        extraDependencies: [],
        minReusableHeightPx: y,
        isDirty: false,
        children: fnEdges,
      };
      colEdges.push({
        position: { u: c * (colWidthPx + colGapPx), v: 0 },
        box: colBox,
      });
      maxColHeightPx = Math.max(maxColHeightPx, y);
    }

    const topPaddingPx = isSeparator ? 4 : 2;
    for (const ce of colEdges) {
      ce.position.v += topPaddingPx;
    }

    const containerBox: PlacedFootnoteContainerBox = {
      boxId: allocPlacedBoxId(isSeparator ? 'js-fn-sep' : 'js-fn-container'),
      kind: PlacedBoxKind.FootnoteContainer,
      node: items[0].story,
      isSeparator,
      size: { nf: totalWidthPx, Qd: maxColHeightPx + topPaddingPx },
      enterBreak: null,
      outgoingBreak: null,
      exitReason: BlockExitReason.Normal,
      fieldFlags: sumEdgeFlags(colEdges),
      extraDependencies: [],
      minReusableHeightPx: maxColHeightPx + topPaddingPx,
      isDirty: false,
      children: colEdges,
    };
    return { kind: 0, box: containerBox, fromCache: false };
  }

  private collectFloatingGraphicsForPage(
    sectionEdges: readonly BoxEdge<PlacedSectionBox>[],
  ): BoxEdge<PlacedFloatingGraphicBox>[] {
    const out: BoxEdge<PlacedFloatingGraphicBox>[] = [];
    const visit = (edges: readonly BoxEdge[], ox: number, oy: number): void => {
      for (const e of edges) {
        const bx = ox + e.position.u;
        const by = oy + e.position.v;
        const b = e.box;
        if ('children' in b && Array.isArray(b.children)) {
          visit(b.children, bx, by);
        }
        if (b.kind === PlacedBoxKind.Paragraph && b.startCp === 0) {
          for (const fl of b.node.readerProps.floatingImages ?? []) {
            const floatBox: PlacedFloatingGraphicBox = {
              boxId: allocPlacedBoxId('js-float'),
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
            out.push({ position: { u: fx, v: fy }, box: floatBox });
          }
        }
      }
    };
    visit(sectionEdges, 0, 0);
    return out;
  }

  // --------------------------------------------------------------------------
  // 6. 分节多栏排版与 16px 倍增+二分尾栏平衡 (`A6b.UQa` & `A6b.BKf`)
  // --------------------------------------------------------------------------

  private formatSection(
    section: SectionNode,
    enterBreak: JsSectionBreakToken | null,
    availableHeightPx: number,
    params: SubFormatParams,
    budget: LayoutTimeBudget,
  ): SubTaskResult<PlacedSectionBox> {
    const hit = this.lookupMemoizedSubBox<PlacedSectionBox>(
      PlacedBoxKind.Section,
      section,
      enterBreak,
      section.bodyWidthPx,
      availableHeightPx,
      params,
    );
    if (hit) {
      return {
        kind: 0,
        box: hit.box as PlacedSectionBox,
        fromCache: true,
        nextLineNumber: hit.nextLineNumber,
      };
    }

    let best = this.formatSectionColumns(section, enterBreak, availableHeightPx, false, params, budget);
    if (best.kind !== 0) return best;

    // A6b 尾栏平衡准入：多栏、本节全部排完（Ra == null）、后接连续分节符（!bpd）且无手动分栏（!lPb）
    const hasManualColBreak = best.box.children.some(
      (c) => c.box.exitReason === BlockExitReason.ManualColumnBreak,
    );
    const shouldBalance =
      section.columns.count > 1 &&
      best.box.outgoingBreak === null &&
      params.isFollowedByContinuousSection &&
      !hasManualColBreak;

    if (shouldBalance && availableHeightPx > 16) {
      let low = 16;
      let high = 16;
      let foundUpper = false;
      const maxH = Math.max(16, Math.floor(availableHeightPx / 16) * 16);

      while (!foundUpper && high < maxH) {
        if (!budget.hasRemainingTime) return { kind: 2 };
        const probe = this.formatSectionColumns(section, enterBreak, high, true, params, budget);
        if (probe.kind === 2) return { kind: 2 };
        if (probe.kind === 0 && probe.box.outgoingBreak === null) {
          foundUpper = true;
          best = probe;
        } else {
          low = high;
          high = Math.min(high * 2, maxH);
        }
      }

      while (high - low > 16) {
        if (!budget.hasRemainingTime) return { kind: 2 };
        const mid = 16 * Math.floor((low + (high - low) / 2) / 16);
        const probe = this.formatSectionColumns(section, enterBreak, mid, true, params, budget);
        if (probe.kind === 2) return { kind: 2 };
        if (probe.kind === 0 && probe.box.outgoingBreak === null) {
          high = mid;
          best = probe;
        } else {
          low = mid;
        }
      }
    }

    this.storeMemoizedSubBox({
      box: best.box,
      columnWidth: section.bodyWidthPx,
      availableHeight: availableHeightPx,
      forceBreak: params.forceBreak,
      allowPageBreakBefore: params.allowPageBreakBefore,
      isFollowedByContinuousSection: params.isFollowedByContinuousSection,
      lineNumStart: params.lineNumStart,
      lineNumCountBy: params.lineNumCountBy,
      nextLineNumber: best.nextLineNumber,
      fieldCtx: params.fieldCtx,
    });
    return best;
  }

  private formatSectionColumns(
    section: SectionNode,
    enterBreak: JsSectionBreakToken | null,
    heightLimitPx: number,
    balanced: boolean,
    params: SubFormatParams,
    budget: LayoutTimeBudget,
  ): SubTaskResult<PlacedSectionBox> {
    const cols = section.columns;
    const colCount = Math.max(1, cols.count);
    const equalColWidthPx =
      colCount <= 1
        ? section.bodyWidthPx
        : Math.max(18, (section.bodyWidthPx - cols.gapPx * (colCount - 1)) / colCount);

    const trackEdges: BoxEdge<PlacedTrackBox>[] = [];
    const extraDeps: AnyModelNode[] = [];
    let curTrackBreak: JsTrackBreakToken | null = enterBreak?.trackBreak ?? null;
    let curLineNum = params.lineNumStart;
    let maxTrackHeightPx = 0;
    let cursorXPx = 0;
    let lastExitReason: BlockExitReason = BlockExitReason.Normal;

    for (let colIdx = 0; colIdx < colCount; colIdx++) {
      if (!budget.hasRemainingTime) return { kind: 2 };
      const colWidthPx =
        cols.equalWidth || cols.custom.length <= colIdx ? equalColWidthPx : cols.custom[colIdx].widthPx;
      const colSpaceAfterPx =
        cols.equalWidth || cols.custom.length <= colIdx ? cols.gapPx : cols.custom[colIdx].spacePx;

      const colParams: SubFormatParams = {
        ...params,
        forceBreak: params.forceBreak && colIdx === 0,
        allowPageBreakBefore: colIdx > 0 ? true : params.allowPageBreakBefore,
        lineNumStart: curLineNum,
      };

      const tkRes = this.formatTrack(
        section,
        section.children,
        curTrackBreak,
        colWidthPx,
        heightLimitPx,
        colParams,
        budget,
      );
      if (tkRes.kind === 2) return { kind: 2 };
      if (tkRes.kind === 1) {
        extraDeps.push(...tkRes.extraDeps);
        if (colIdx === 0) {
          return { kind: 1, extraDeps };
        }
        break;
      }

      const tkBox = tkRes.box;
      const xPos = section.isRtlColumns ? section.bodyWidthPx - cursorXPx - colWidthPx : cursorXPx;
      trackEdges.push({
        position: { u: xPos, v: 0 },
        box: tkBox,
      });
      cursorXPx += colWidthPx + colSpaceAfterPx;
      maxTrackHeightPx = Math.max(maxTrackHeightPx, tkBox.size.Qd);
      curLineNum = tkRes.nextLineNumber;
      curTrackBreak = tkBox.outgoingBreak as JsTrackBreakToken | null;
      lastExitReason = tkBox.exitReason;
      extraDeps.push(...tkBox.extraDependencies);

      if (curTrackBreak === null || lastExitReason === BlockExitReason.ManualPageBreak) {
        break;
      }
    }

    const secOutgoing = curTrackBreak ? new JsSectionBreakToken(section, curTrackBreak) : null;
    const secBox: PlacedSectionBox = {
      boxId: allocPlacedBoxId('js-sec'),
      kind: PlacedBoxKind.Section,
      node: section,
      size: { nf: section.bodyWidthPx, Qd: maxTrackHeightPx },
      enterBreak,
      outgoingBreak: secOutgoing,
      exitReason:
        lastExitReason === BlockExitReason.ManualPageBreak
          ? BlockExitReason.ManualPageBreak
          : BlockExitReason.Normal,
      fieldFlags: sumEdgeFlags(trackEdges),
      extraDependencies: extraDeps,
      minReusableHeightPx: secOutgoing === null && !balanced ? maxTrackHeightPx : INFINITE_HEIGHT_PX,
      isDirty: false,
      balanced,
      children: trackEdges,
    };
    return { kind: 0, box: secBox, fromCache: false, nextLineNumber: curLineNum };
  }

  // --------------------------------------------------------------------------
  // 7. 栏内块流与段距折叠 / `keepWithNext` 回滚 (`lTg.UQa`)
  // --------------------------------------------------------------------------

  private resolveParagraphEffectiveBeforePx(
    para: ParagraphNode,
    isFirstInTrack: boolean,
    prevBlock: BlockNode | null,
  ): number {
    const rp = para.readerProps;
    let beforePx: number;
    if (rp.spaceBeforeAuto) {
      const sameList =
        prevBlock !== null &&
        prevBlock.kind === ModelNodeKind.Paragraph &&
        rp.listId !== undefined &&
        prevBlock.readerProps.listId === rp.listId;
      beforePx = isFirstInTrack || sameList ? 0 : rp.spaceBeforePx;
    } else {
      beforePx = rp.spaceBeforePx;
    }
    if (
      rp.contextualSpacing &&
      prevBlock !== null &&
      prevBlock.kind === ModelNodeKind.Paragraph &&
      prevBlock.readerProps.styleId === rp.styleId
    ) {
      beforePx = 0;
    }
    return beforePx;
  }

  private resolveParagraphEffectiveAfterPx(para: ParagraphNode, nextBlock: BlockNode | null): number {
    const rp = para.readerProps;
    let afterPx: number;
    if (rp.spaceAfterAuto) {
      const sameList =
        nextBlock !== null &&
        nextBlock.kind === ModelNodeKind.Paragraph &&
        rp.listId !== undefined &&
        nextBlock.readerProps.listId === rp.listId;
      afterPx = sameList ? 0 : rp.spaceAfterPx;
    } else {
      afterPx = rp.spaceAfterPx;
    }
    if (
      rp.contextualSpacing &&
      nextBlock !== null &&
      nextBlock.kind === ModelNodeKind.Paragraph &&
      nextBlock.readerProps.styleId === rp.styleId
    ) {
      afterPx = 0;
    }
    return afterPx;
  }

  private formatTrack(
    containerNode: AnyModelNode,
    allBlocks: readonly BlockNode[],
    enterBreak: JsTrackBreakToken | null,
    columnWidthPx: number,
    availableHeightPx: number,
    params: SubFormatParams,
    budget: LayoutTimeBudget,
  ): SubTaskResult<PlacedTrackBox> {
    const visibleBlocks: BlockNode[] = [];
    const extraDeps: AnyModelNode[] = [];
    for (const b of allBlocks) {
      if (this.tree.isNodeHidden(b)) {
        extraDeps.push(b);
      } else {
        visibleBlocks.push(b);
      }
    }

    if (visibleBlocks.length === 0) {
      return {
        kind: 0,
        box: {
          boxId: allocPlacedBoxId('js-track-empty'),
          kind: PlacedBoxKind.Track,
          node: containerNode,
          size: { nf: columnWidthPx, Qd: 0 },
          enterBreak,
          outgoingBreak: null,
          exitReason: BlockExitReason.Normal,
          fieldFlags: EMPTY_FIELD_FLAGS,
          extraDependencies: extraDeps,
          minReusableHeightPx: 0,
          isDirty: false,
          children: [],
        },
        fromCache: false,
        nextLineNumber: params.lineNumStart,
      };
    }

    let startIdx = 0;
    if (enterBreak) {
      const foundIdx = visibleBlocks.findIndex((b) => b.id === enterBreak.currentBlock.id);
      startIdx = foundIdx >= 0 ? foundIdx : 0;
    }

    interface PlacedTrackEntry {
      edge: BoxEdge;
      block: BlockNode;
      bottomY: number;
      lineNumAfter: number | undefined;
      exitReason: BlockExitReason;
    }

    const placedEntries: PlacedTrackEntry[] = [];
    let safeCutCount = 0;
    let safeHeightPx = 0;
    let safeLineNum = params.lineNumStart;

    let curY = 0;
    let curLineNum = params.lineNumStart;
    let allowPageBreakBefore = params.allowPageBreakBefore;
    let pendingBeforePx = 0;
    let finalExitReason: BlockExitReason = BlockExitReason.Normal;
    let stoppedAtIdx = visibleBlocks.length;
    let stoppedWithInnerBreak: JsParagraphBreakToken | JsTableBreakToken | null = null;

    const firstBlock = visibleBlocks[startIdx];
    const firstInnerBreak =
      enterBreak && enterBreak.currentBlock.id === firstBlock.id ? enterBreak.blockBreak : null;
    if (firstInnerBreak !== null) {
      pendingBeforePx = 0;
    } else if (enterBreak && enterBreak.currentBlock.id === firstBlock.id) {
      pendingBeforePx =
        firstBlock.kind === ModelNodeKind.Paragraph ? (firstBlock.readerProps.borderTopWidthPx ?? 0) : 0;
    } else if (firstBlock.kind === ModelNodeKind.Paragraph) {
      pendingBeforePx =
        this.resolveParagraphEffectiveBeforePx(firstBlock, true, null) +
        (firstBlock.readerProps.borderTopWidthPx ?? 0);
    }

    for (let idx = startIdx; idx < visibleBlocks.length; idx++) {
      if (!budget.hasRemainingTime) return { kind: 2 };
      const block = visibleBlocks[idx];
      const nextBlock = idx + 1 < visibleBlocks.length ? visibleBlocks[idx + 1] : null;
      const innerBreak = idx === startIdx ? firstInnerBreak : null;

      // pageBreakBefore 判定（仅在 Section 顶层轨道、首字符处且允许断页时触发）
      if (
        block.kind === ModelNodeKind.Paragraph &&
        block.readerProps.pageBreakBefore &&
        allowPageBreakBefore &&
        innerBreak === null &&
        containerNode.kind === ModelNodeKind.Section
      ) {
        finalExitReason = BlockExitReason.ManualPageBreak;
        safeCutCount = placedEntries.length;
        safeHeightPx = curY;
        safeLineNum = curLineNum;
        stoppedAtIdx = idx;
        stoppedWithInnerBreak = null;
        extraDeps.push(block);
        break;
      }
      allowPageBreakBefore = true;

      // 计算本块段后距 B 与下一块折叠后的段前距 F（对应 lTg 相邻块段距合并公式）
      let curAfterPx = 0;
      let nextCollapsedBeforePx = 0;
      if (block.kind === ModelNodeKind.Paragraph) {
        const rawAfter = this.resolveParagraphEffectiveAfterPx(block, nextBlock);
        const sameBorderWithNext =
          nextBlock !== null &&
          nextBlock.kind === ModelNodeKind.Paragraph &&
          block.readerProps.styleId === nextBlock.readerProps.styleId &&
          Boolean(block.readerProps.borders?.bottom) &&
          Boolean(nextBlock.readerProps.borders?.top);
        const borderBottom = sameBorderWithNext ? 0 : (block.readerProps.borderBottomWidthPx ?? 0);

        if (nextBlock !== null && nextBlock.kind === ModelNodeKind.Paragraph) {
          const rawNextBefore = this.resolveParagraphEffectiveBeforePx(nextBlock, false, block);
          const collapsedNext = Math.max(0, rawNextBefore - rawAfter);
          const nextBorderTop = sameBorderWithNext ? 0 : (nextBlock.readerProps.borderTopWidthPx ?? 0);
          curAfterPx = rawAfter + borderBottom;
          nextCollapsedBeforePx = collapsedNext + nextBorderTop;
        } else {
          curAfterPx = rawAfter + borderBottom;
          nextCollapsedBeforePx = 0;
        }
      } else if (nextBlock !== null && nextBlock.kind === ModelNodeKind.Paragraph) {
        nextCollapsedBeforePx =
          this.resolveParagraphEffectiveBeforePx(nextBlock, false, block) +
          (nextBlock.readerProps.borderTopWidthPx ?? 0);
      }

      const clampedBeforePx = Math.max(0, Math.min(pendingBeforePx, Math.max(0, availableHeightPx - curY)));
      const availForBlockPx = Math.max(0, availableHeightPx - curY - clampedBeforePx);

      const childParams: SubFormatParams = {
        ...params,
        forceBreak: params.forceBreak && placedEntries.length === 0,
        lineNumStart: curLineNum,
      };

      let formattedBox: PlacedParagraphBox | PlacedTableBox;
      let nextLineNum = curLineNum;
      if (block.kind === ModelNodeKind.Paragraph) {
        const pRes = this.formatParagraph(
          block,
          innerBreak as JsParagraphBreakToken | null,
          columnWidthPx,
          availForBlockPx,
          childParams,
          budget,
        );
        if (pRes.kind === 2) return { kind: 2 };
        if (pRes.kind === 1) {
          extraDeps.push(...pRes.extraDeps, block);
          stoppedAtIdx = idx;
          stoppedWithInnerBreak = innerBreak;
          break;
        }
        formattedBox = pRes.box;
        nextLineNum = pRes.nextLineNumber;
      } else {
        const tRes = this.formatTable(
          block,
          innerBreak as JsTableBreakToken | null,
          columnWidthPx,
          availForBlockPx,
          childParams,
          budget,
        );
        if (tRes.kind === 2) return { kind: 2 };
        if (tRes.kind === 1) {
          extraDeps.push(...tRes.extraDeps, block);
          stoppedAtIdx = idx;
          stoppedWithInnerBreak = innerBreak;
          break;
        }
        formattedBox = tRes.box;
      }

      // 块水平对齐（段落由 line-core 内部缩进，表格按 alignment: 0=left+indent, 1=center, 2=right）
      let blockXPx = 0;
      if (block.kind === ModelNodeKind.Table) {
        if (block.alignment === 1) {
          blockXPx = (columnWidthPx - formattedBox.size.nf) / 2;
        } else if (block.alignment === 2) {
          blockXPx = columnWidthPx - formattedBox.size.nf;
        } else {
          blockXPx = block.indentPx ?? 0;
        }
      }

      const effectiveAfterPx =
        formattedBox.outgoingBreak !== null
          ? 0
          : Math.max(0, Math.min(curAfterPx, Math.max(0, availForBlockPx - formattedBox.size.Qd)));

      const edge: BoxEdge = {
        position: { u: blockXPx, v: curY + clampedBeforePx },
        box: formattedBox,
        spaceBeforePx: clampedBeforePx,
        spaceAfterPx: effectiveAfterPx,
      };
      curY += clampedBeforePx + formattedBox.size.Qd + effectiveAfterPx;
      curLineNum = nextLineNum;
      extraDeps.push(...formattedBox.extraDependencies);

      placedEntries.push({
        edge,
        block,
        bottomY: curY,
        lineNumAfter: curLineNum,
        exitReason: formattedBox.exitReason,
      });

      if (params.forceBreak && curY > availableHeightPx && placedEntries.length > 1) {
        stoppedAtIdx = idx;
        break;
      }

      const hasKeepWithNext =
        block.kind === ModelNodeKind.Paragraph && Boolean(block.readerProps.keepWithNext);
      if (
        params.forceBreak ||
        !hasKeepWithNext ||
        formattedBox.exitReason !== BlockExitReason.Normal ||
        formattedBox.outgoingBreak !== null
      ) {
        safeCutCount = placedEntries.length;
        safeHeightPx = curY;
        safeLineNum = curLineNum;
      }

      finalExitReason = formattedBox.exitReason;
      if (formattedBox.outgoingBreak !== null) {
        stoppedAtIdx = idx;
        stoppedWithInnerBreak = formattedBox.outgoingBreak as JsParagraphBreakToken | JsTableBreakToken;
        safeCutCount = placedEntries.length;
        safeHeightPx = curY;
        safeLineNum = curLineNum;
        break;
      }
      if (finalExitReason !== BlockExitReason.Normal) {
        stoppedAtIdx = idx + 1;
        stoppedWithInnerBreak = null;
        safeCutCount = placedEntries.length;
        safeHeightPx = curY;
        safeLineNum = curLineNum;
        break;
      }

      pendingBeforePx = nextCollapsedBeforePx;
      stoppedAtIdx = idx + 1;
      stoppedWithInnerBreak = null;
    }

    // 若已正常排至容器末尾，末段上的 keepWithNext 自动提交不回滚
    if (stoppedAtIdx >= visibleBlocks.length && stoppedWithInnerBreak === null) {
      safeCutCount = placedEntries.length;
      safeHeightPx = curY;
      safeLineNum = curLineNum;
    }

    // 若整条轨道由单条长 keepWithNext 链组成且当前处于 forceBreak，为确保前进必须提交已排块
    if (safeCutCount === 0 && params.forceBreak && placedEntries.length > 0) {
      safeCutCount = placedEntries.length;
      safeHeightPx = curY;
      safeLineNum = curLineNum;
    }

    if (safeCutCount < placedEntries.length) {
      for (let k = safeCutCount; k < placedEntries.length; k++) {
        walkPlacedBoxes(placedEntries[k].edge.box, (b) => extraDeps.push(b.node));
      }
    }

    if (safeCutCount === 0) {
      return { kind: 1, extraDeps: [containerNode, ...extraDeps] };
    }

    const committed = placedEntries.slice(0, safeCutCount);
    const lastEntry = committed[committed.length - 1];
    let outgoingTrackBreak: JsTrackBreakToken | null = null;

    if (safeCutCount < placedEntries.length) {
      // keepWithNext 回滚到了第 safeCutCount 个已探查块的起始处
      const resumeBlock = placedEntries[safeCutCount].block;
      outgoingTrackBreak = new JsTrackBreakToken(containerNode, resumeBlock, null);
      finalExitReason = BlockExitReason.Normal;
    } else if (stoppedWithInnerBreak !== null) {
      outgoingTrackBreak = new JsTrackBreakToken(containerNode, lastEntry.block, stoppedWithInnerBreak);
    } else if (stoppedAtIdx < visibleBlocks.length) {
      outgoingTrackBreak = new JsTrackBreakToken(containerNode, visibleBlocks[stoppedAtIdx], null);
    }

    const committedEdges = committed.map((c) => c.edge);
    const trackBox: PlacedTrackBox = {
      boxId: allocPlacedBoxId('js-track'),
      kind: PlacedBoxKind.Track,
      node: containerNode,
      size: { nf: columnWidthPx, Qd: safeHeightPx },
      enterBreak,
      outgoingBreak: outgoingTrackBreak,
      exitReason: finalExitReason,
      fieldFlags: sumEdgeFlags(committedEdges),
      extraDependencies: extraDeps,
      minReusableHeightPx: outgoingTrackBreak === null ? safeHeightPx : INFINITE_HEIGHT_PX,
      isDirty: false,
      children: committedEdges,
    };

    return {
      kind: 0,
      box: trackBox,
      fromCache: false,
      nextLineNumber: safeLineNum,
    };
  }

  // --------------------------------------------------------------------------
  // 8. 段落行适配、孤行控制与单矩形浮动避让 (`mQb` + `sOb` + `pOb/Ped`)
  // --------------------------------------------------------------------------

  private extractSingleFloatCutout(para: ParagraphNode, startCp: number): FloatCutoutRectPx | null {
    if (startCp > 0) return null;
    for (const fl of para.readerProps.floatingImages ?? []) {
      if (fl.wrapKind !== 0 && fl.widthPx > 0 && fl.heightPx > 0) {
        const alignRight = fl.wrapSide === 'left' || fl.offsetXPx > 180;
        return {
          widthPx: fl.widthPx + 12,
          heightPx: Math.max(0, fl.offsetYPx) + fl.heightPx + 4,
          alignRight,
        };
      }
    }
    return null;
  }

  private formatParagraph(
    para: ParagraphNode,
    enterBreak: JsParagraphBreakToken | null,
    columnWidthPx: number,
    availableHeightPx: number,
    params: SubFormatParams,
    budget: LayoutTimeBudget,
  ): SubTaskResult<PlacedParagraphBox> {
    const hit = this.lookupMemoizedSubBox<PlacedParagraphBox>(
      PlacedBoxKind.Paragraph,
      para,
      enterBreak,
      columnWidthPx,
      availableHeightPx,
      params,
    );
    if (hit) {
      return {
        kind: 0,
        box: hit.box as PlacedParagraphBox,
        fromCache: true,
        nextLineNumber: hit.nextLineNumber,
      };
    }
    if (!budget.hasRemainingTime) return { kind: 2 };

    const startCp = enterBreak?.startCp ?? 0;
    const cutout = this.extractSingleFloatCutout(para, startCp);
    const session = this.lineEngine.createParagraphMeasureSession(para, columnWidthPx, cutout, params.fieldCtx);

    const rp = para.readerProps;
    const widowControl = Boolean(rp.widowControl);
    const keepTogether = Boolean(rp.keepTogether);
    const borderBottomPx = rp.borderBottomWidthPx ?? 0;
    const maxFloatBottomPx = cutout ? cutout.heightPx : 0;
    const effectiveLimitPx =
      params.forceBreak && maxFloatBottomPx > availableHeightPx ? maxFloatBottomPx : availableHeightPx;

    const candidateLines: PlacedLine[] = [];
    let safeLineCount = 0;
    let safeHeightPx = 0;

    let cpCursor = startCp;
    const activeLineNum = params.lineNumStart !== undefined && !rp.suppressLineNumbers;
    let seqLineNum = params.lineNumStart ?? 1;

    while (cpCursor < session.effectiveTotalCpCount) {
      const { origin, metrics } = session.formatLine(cpCursor);
      const lineBottomPx = origin.v + metrics.lineHeightPx;
      const tailBorderPx = metrics.isParaEnd ? borderBottomPx : 0;

      const overflow = lineBottomPx + tailBorderPx > effectiveLimitPx + 0.01;
      const floatOverflow = !params.forceBreak && cutout !== null && maxFloatBottomPx > effectiveLimitPx + 0.01;

      let usedTrim = false;
      let commitAndStop = false;
      let stopBeforeLine = false;

      if (overflow || floatOverflow) {
        if (
          overflow &&
          !floatOverflow &&
          lineBottomPx - metrics.trailingTrimPx + tailBorderPx <= effectiveLimitPx + 0.01
        ) {
          usedTrim = true;
          commitAndStop = true;
        } else if (params.forceBreak && candidateLines.length === 0) {
          commitAndStop = true;
        } else {
          stopBeforeLine = true;
        }
      } else if (metrics.isManualBreak) {
        commitAndStop = true;
      }

      // 孤行保护 Pdc：
      // 1) candidateLines.length === 1 时不登记为安全切点，防止在栏底独留首行孤行；
      // 2) 当本行已是段末行（metrics.isParaEnd）且因超限触发 stopBeforeLine 时，不把上一行记为安全点，防止把末行孤零零推到下栏顶！
      const countSoFar = candidateLines.length;
      if (params.forceBreak || !widowControl || (countSoFar > 1 && !metrics.isParaEnd)) {
        if (countSoFar > 0) {
          safeLineCount = countSoFar;
          const prevLine = candidateLines[countSoFar - 1];
          safeHeightPx = prevLine.origin.v + prevLine.lineHeightPx;
        }
      }

      if (stopBeforeLine) {
        break;
      }

      const assignedNum =
        activeLineNum && params.lineNumCountBy > 0 && seqLineNum % params.lineNumCountBy === 0
          ? seqLineNum
          : undefined;
      if (activeLineNum) seqLineNum++;

      candidateLines.push({
        origin: { u: origin.u, v: origin.v },
        startCp: metrics.startCp,
        endCp: metrics.endCp,
        ascentPx: metrics.ascentPx,
        lineHeightPx: metrics.lineHeightPx,
        trailingTrimPx: metrics.trailingTrimPx,
        isLastInPara: metrics.isParaEnd,
        isManualBreak: metrics.isManualBreak,
        manualBreakKind: metrics.manualBreakKind,
        leftCutPx: metrics.leftCutPx,
        rightCutPx: metrics.rightCutPx,
        lineNumber: assignedNum,
      });
      cpCursor = metrics.endCp;

      const curBottomPx = usedTrim ? lineBottomPx - metrics.trailingTrimPx : lineBottomPx;
      if (metrics.isParaEnd || commitAndStop) {
        safeLineCount = candidateLines.length;
        safeHeightPx = Math.max(curBottomPx, cutout ? Math.min(maxFloatBottomPx, effectiveLimitPx) : 0);
        break;
      }
    }

    if (safeLineCount === 0) {
      return { kind: 1, extraDeps: [para] };
    }

    const committedLines = candidateLines.slice(0, safeLineCount);
    const lastLine = committedLines[committedLines.length - 1];
    const isParaEnd = lastLine.isLastInPara;

    // keepTogether 检查：未完结、非手动断点、非 forceBreak 且从段首起排时拒绝半段切分
    const canSplit = (!keepTogether || lastLine.isManualBreak || params.forceBreak || startCp > 0);
    if (!isParaEnd && !canSplit) {
      return { kind: 1, extraDeps: [para] };
    }

    // 手动分栏若恰好在段尾 EOP 前，与 WLAD 保持一致：将 EOP 留给下一栏
    let endCp = lastLine.endCp;
    let effectiveParaEnd = isParaEnd;
    let exitReason: BlockExitReason = BlockExitReason.Normal;
    if (lastLine.isManualBreak) {
      exitReason =
        lastLine.manualBreakKind === 0
          ? BlockExitReason.ManualPageBreak
          : BlockExitReason.ManualColumnBreak;
      if (
        exitReason === BlockExitReason.ManualColumnBreak &&
        isParaEnd &&
        lastLine.startCp < session.effectiveTotalCpCount - 1
      ) {
        endCp = session.effectiveTotalCpCount - 1;
        lastLine.endCp = endCp;
        lastLine.isLastInPara = false;
        effectiveParaEnd = false;
      }
    }

    const outgoingBreak = effectiveParaEnd ? null : new JsParagraphBreakToken(para, endCp);
    const fieldFlags = inspectParagraphFieldFlags(para, startCp, endCp, effectiveParaEnd);
    const nextLineNumber = activeLineNum
      ? (params.lineNumStart ?? 1) + committedLines.length
      : params.lineNumStart;

    const paraBox: PlacedParagraphBox = {
      boxId: allocPlacedBoxId('js-para'),
      kind: PlacedBoxKind.Paragraph,
      node: para,
      size: { nf: columnWidthPx, Qd: safeHeightPx },
      enterBreak,
      outgoingBreak,
      exitReason,
      fieldFlags,
      extraDependencies: [],
      minReusableHeightPx:
        outgoingBreak === null && committedLines.length === candidateLines.length
          ? safeHeightPx + borderBottomPx
          : INFINITE_HEIGHT_PX,
      isDirty: false,
      startCp,
      endCp,
      isEndOfParagraph: effectiveParaEnd,
      lines: committedLines,
      fieldContext: params.fieldCtx,
    };

    this.storeMemoizedSubBox({
      box: paraBox,
      columnWidth: columnWidthPx,
      availableHeight: availableHeightPx,
      forceBreak: params.forceBreak,
      allowPageBreakBefore: params.allowPageBreakBefore,
      isFollowedByContinuousSection: params.isFollowedByContinuousSection,
      lineNumStart: params.lineNumStart,
      lineNumCountBy: params.lineNumCountBy,
      nextLineNumber,
      fieldCtx: params.fieldCtx,
    });

    return {
      kind: 0,
      box: paraBox,
      fromCache: false,
      nextLineNumber,
    };
  }

  // --------------------------------------------------------------------------
  // 9. 表格两遍分页 (`oQb` → Pass 1 `VOb / QOb` → Pass 2 `ZOb / XOb / WOb`)
  // --------------------------------------------------------------------------

  private formatTable(
    table: TableNode,
    enterBreak: JsTableBreakToken | null,
    columnWidthPx: number,
    availableHeightPx: number,
    params: SubFormatParams,
    budget: LayoutTimeBudget,
  ): SubTaskResult<PlacedTableBox> {
    const hit = this.lookupMemoizedSubBox<PlacedTableBox>(
      PlacedBoxKind.Table,
      table,
      enterBreak,
      columnWidthPx,
      availableHeightPx,
      params,
    );
    if (hit) {
      return { kind: 0, box: hit.box as PlacedTableBox, fromCache: true };
    }
    if (!budget.hasRemainingTime) return { kind: 2 };

    const rows = table.rows;
    const colCount = Math.max(1, table.columnWidthsPx.length);
    const cellSpacing = Math.max(0, table.cellSpacingPx || 0);
    const spacingDeduct = cellSpacing > 0 ? Math.floor((cellSpacing * (colCount + 1)) / colCount) : 0;
    const effColWidths = table.columnWidthsPx.map((w) => Math.max(4, w - spacingDeduct));
    let totalTableWidthPx = cellSpacing * (colCount + 1);
    for (const w of effColWidths) totalTableWidthPx += w;

    interface CellPass1Info {
      colIndex: number;
      cellNode: TableCellNode;
      colSpan: number;
      rowSpan: number;
      outerWidthPx: number;
      contentWidthPx: number;
      padTopPx: number;
      padBottomPx: number;
      padLeftPx: number;
      trackBox: PlacedTrackBox | null;
      requiredHeightPx: number;
      outgoingTrackBreak: JsTrackBreakToken | null;
      isGhost: boolean;
    }

    interface ActiveRowSpanTracker {
      colIndex: number;
      masterCell: TableCellNode;
      colSpan: number;
      outerWidthPx: number;
      contentWidthPx: number;
      padTopPx: number;
      padBottomPx: number;
      padLeftPx: number;
      remainingRows: number;
      accumulatedHeightPx: number;
      requiredHeightPx: number;
      trackBox: PlacedTrackBox;
      outgoingTrackBreak: JsTrackBreakToken | null;
      ownerCommittedRowListIndex: number;
    }

    interface PlannedRowState {
      rowNode: TableRowNode;
      rowIndexInTable: number;
      isRepeatedHeader: boolean;
      isCarriedRow: boolean;
      lockedHeightPx: number;
      cells: CellPass1Info[];
      spannedHeightByCol: Map<number, number>;
      spannedRowCountByCol: Map<number, number>;
    }

    const computeSpannedWidth = (colStart: number, span: number): number => {
      let w = 0;
      const end = Math.min(colCount, colStart + span);
      for (let c = colStart; c < end; c++) {
        w += effColWidths[c] ?? 0;
        if (c > colStart) w += cellSpacing;
      }
      return Math.max(8, w);
    };

    const measureRealCell = (
      cellNode: TableCellNode,
      colIndex: number,
      colSpan: number,
      rowSpan: number,
      cellEnterBreak: JsTrackBreakToken | null,
      cellAvailHeightPx: number,
      cellForceBreak: boolean,
    ): SubTaskResult<PlacedTrackBox> & {
      outerWidthPx?: number;
      contentWidthPx?: number;
      padTopPx?: number;
      padBottomPx?: number;
      padLeftPx?: number;
    } => {
      const outerWidthPx = computeSpannedWidth(colIndex, colSpan);
      const borderL = (cellNode.borders?.left?.thicknessPx ?? 0) / 2;
      const borderR = (cellNode.borders?.right?.thicknessPx ?? 0) / 2;
      const borderT = (cellNode.borders?.top?.thicknessPx ?? 0) / 2;
      const borderB = (cellNode.borders?.bottom?.thicknessPx ?? 0) / 2;

      const padLeftPx = cellNode.paddingPx.left + borderL;
      const padRightPx = cellNode.paddingPx.right + borderR;
      const padTopPx = cellNode.paddingPx.top + borderT;
      const padBottomPx = cellNode.paddingPx.bottom + borderB;

      const contentWidthPx = Math.max(6, outerWidthPx - padLeftPx - padRightPx);
      const contentAvailH = Math.max(0, cellAvailHeightPx - padTopPx - padBottomPx);

      const cellParams: SubFormatParams = {
        ...params,
        forceBreak: cellForceBreak,
        allowPageBreakBefore: false,
        lineNumStart: undefined,
        lineNumCountBy: 0,
      };
      const tkRes = this.formatTrack(
        cellNode,
        cellNode.children,
        cellEnterBreak,
        contentWidthPx,
        contentAvailH,
        cellParams,
        budget,
      );
      if (tkRes.kind !== 0) return tkRes;
      return {
        ...tkRes,
        outerWidthPx,
        contentWidthPx,
        padTopPx,
        padBottomPx,
        padLeftPx,
      };
    };

    const plannedRows: PlannedRowState[] = [];
    const activeSpans = new Map<number, ActiveRowSpanTracker>();
    const extraDeps: AnyModelNode[] = [];
    let usedHeightPx = cellSpacing;

    // 1. 续排页重复表头（Lg?.fDd && !RC）
    if (enterBreak && enterBreak.hasCommittedDataRow && !params.forceBreak) {
      for (let hIdx = 0; hIdx < rows.length && hIdx < enterBreak.nextRowIndex; hIdx++) {
        const hRow = rows[hIdx];
        if (!hRow.isHeader) break;
        const remH = availableHeightPx - usedHeightPx - cellSpacing;
        if (remH <= 0) return { kind: 1, extraDeps: [table, hRow] };

        const hCells: CellPass1Info[] = [];
        let maxCellH = hRow.preferredHeightPx ?? 0;
        for (let c = 0; c < hRow.cells.length; c++) {
          const cell = hRow.cells[c];
          if (cell.isGhost) {
            hCells.push({
              colIndex: c,
              cellNode: cell,
              colSpan: 1,
              rowSpan: 0,
              outerWidthPx: 0,
              contentWidthPx: 0,
              padTopPx: 0,
              padBottomPx: 0,
              padLeftPx: 0,
              trackBox: null,
              requiredHeightPx: 0,
              outgoingTrackBreak: null,
              isGhost: true,
            });
            continue;
          }
          const span = Math.max(1, cell.colSpan);
          const mRes = measureRealCell(cell, c, span, 1, null, remH, false);
          if (mRes.kind === 2) return { kind: 2 };
          if (mRes.kind === 1 || mRes.box.outgoingBreak !== null) {
            return { kind: 1, extraDeps: [table, hRow] };
          }
          const reqH = mRes.box.size.Qd + (mRes.padTopPx ?? 0) + (mRes.padBottomPx ?? 0);
          maxCellH = Math.max(maxCellH, reqH);
          hCells.push({
            colIndex: c,
            cellNode: cell,
            colSpan: span,
            rowSpan: 1,
            outerWidthPx: mRes.outerWidthPx ?? 0,
            contentWidthPx: mRes.contentWidthPx ?? 0,
            padTopPx: mRes.padTopPx ?? 0,
            padBottomPx: mRes.padBottomPx ?? 0,
            padLeftPx: mRes.padLeftPx ?? 0,
            trackBox: mRes.box,
            requiredHeightPx: reqH,
            outgoingTrackBreak: null,
            isGhost: false,
          });
        }
        if (usedHeightPx + maxCellH + cellSpacing > availableHeightPx) {
          return { kind: 1, extraDeps: [table, hRow] };
        }
        plannedRows.push({
          rowNode: hRow,
          rowIndexInTable: hIdx,
          isRepeatedHeader: true,
          isCarriedRow: false,
          lockedHeightPx: maxCellH,
          cells: hCells,
          spannedHeightByCol: new Map(),
          spannedRowCountByCol: new Map(),
        });
        usedHeightPx += maxCellH + cellSpacing;
      }
    }

    const headerRowCountOnPage = plannedRows.length;

    // 2. 恢复跨页携带的纵向合并主格（carriedSpans -> carriedRow，随后在 XOb 中合入首条数据行）
    if (enterBreak && enterBreak.carriedSpans.length > 0) {
      const targetRow = rows[enterBreak.nextRowIndex] ?? rows[rows.length - 1];
      const carriedCells: CellPass1Info[] = [];
      const remH = Math.max(0, availableHeightPx - usedHeightPx - cellSpacing);
      for (let c = 0; c < colCount; c++) {
        const sp = enterBreak.carriedSpans.find((s) => s.colIndex === c);
        if (!sp) {
          carriedCells.push({
            colIndex: c,
            cellNode: targetRow.cells[c] ?? targetRow.cells[0],
            colSpan: 1,
            rowSpan: 0,
            outerWidthPx: 0,
            contentWidthPx: 0,
            padTopPx: 0,
            padBottomPx: 0,
            padLeftPx: 0,
            trackBox: null,
            requiredHeightPx: 0,
            outgoingTrackBreak: null,
            isGhost: true,
          });
          continue;
        }
        let tkBox: PlacedTrackBox;
        let outerW = computeSpannedWidth(sp.colIndex, sp.colSpan);
        let contentW = outerW;
        let padT = sp.masterCell.paddingPx.top;
        let padB = sp.masterCell.paddingPx.bottom;
        let padL = sp.masterCell.paddingPx.left;

        if (sp.innerBreak) {
          const mRes = measureRealCell(
            sp.masterCell,
            sp.colIndex,
            sp.colSpan,
            sp.remainingRows,
            sp.innerBreak,
            remH,
            params.forceBreak,
          );
          if (mRes.kind === 2) return { kind: 2 };
          if (mRes.kind === 1) return { kind: 1, extraDeps: [table, sp.masterCell] };
          tkBox = mRes.box;
          outerW = mRes.outerWidthPx ?? outerW;
          contentW = mRes.contentWidthPx ?? contentW;
          padT = mRes.padTopPx ?? padT;
          padB = mRes.padBottomPx ?? padB;
          padL = mRes.padLeftPx ?? padL;
        } else {
          tkBox = {
            boxId: allocPlacedBoxId('js-track-carry-empty'),
            kind: PlacedBoxKind.Track,
            node: sp.masterCell,
            size: { nf: Math.max(6, outerW - padL - sp.masterCell.paddingPx.right), Qd: 0 },
            enterBreak: null,
            outgoingBreak: null,
            exitReason: BlockExitReason.Normal,
            fieldFlags: EMPTY_FIELD_FLAGS,
            extraDependencies: [],
            minReusableHeightPx: 0,
            isDirty: false,
            children: [],
          };
        }
        const reqH = tkBox.size.Qd + padT + padB;
        const plannedIdx = plannedRows.length;
        activeSpans.set(sp.colIndex, {
          colIndex: sp.colIndex,
          masterCell: sp.masterCell,
          colSpan: sp.colSpan,
          outerWidthPx: outerW,
          contentWidthPx: contentW,
          padTopPx: padT,
          padBottomPx: padB,
          padLeftPx: padL,
          remainingRows: sp.remainingRows,
          accumulatedHeightPx: 0,
          requiredHeightPx: reqH,
          trackBox: tkBox,
          outgoingTrackBreak: tkBox.outgoingBreak as JsTrackBreakToken | null,
          ownerCommittedRowListIndex: plannedIdx,
        });
        carriedCells.push({
          colIndex: sp.colIndex,
          cellNode: sp.masterCell,
          colSpan: sp.colSpan,
          rowSpan: sp.remainingRows,
          outerWidthPx: outerW,
          contentWidthPx: contentW,
          padTopPx: padT,
          padBottomPx: padB,
          padLeftPx: padL,
          trackBox: tkBox,
          requiredHeightPx: reqH,
          outgoingTrackBreak: tkBox.outgoingBreak as JsTrackBreakToken | null,
          isGhost: false,
        });
      }
      plannedRows.push({
        rowNode: targetRow,
        rowIndexInTable: enterBreak.nextRowIndex,
        isRepeatedHeader: false,
        isCarriedRow: true,
        lockedHeightPx: 0,
        cells: carriedCells,
        spannedHeightByCol: new Map(),
        spannedRowCountByCol: new Map(),
      });
    }

    // 3. Pass 1 主循环：逐行测量并计算行高 QOb
    const startRowIdx = enterBreak?.nextRowIndex ?? 0;
    let nextRowIdx = startRowIdx;
    let nextRowCellBreaks: Array<JsTrackBreakToken | null> | null = null;
    let committedDataRows = 0;

    for (let rIdx = startRowIdx; rIdx < rows.length; rIdx++) {
      if (!budget.hasRemainingTime) return { kind: 2 };
      const row = rows[rIdx];
      const remHeightPx = availableHeightPx - usedHeightPx - cellSpacing;
      const rowForceBreak = params.forceBreak && committedDataRows === 0;
      if (remHeightPx <= 0.5 && !rowForceBreak) {
        nextRowIdx = rIdx;
        break;
      }

      const incomingCellBreaks =
        rIdx === startRowIdx && enterBreak?.rowCellBreaks ? enterBreak.rowCellBreaks : null;
      const rowCells: CellPass1Info[] = [];
      let singleSpanMaxH = 0;
      let anySingleOrEndingSplit = false;
      let rowFailedToFit = false;
      const cellOutgoingBreaks: Array<JsTrackBreakToken | null> = new Array(row.cells.length).fill(null);

      for (let c = 0; c < row.cells.length; c++) {
        const cell = row.cells[c];
        const cellEnter = incomingCellBreaks ? (incomingCellBreaks[c] ?? null) : null;
        if (cell.isGhost) {
          rowCells.push({
            colIndex: c,
            cellNode: cell,
            colSpan: 1,
            rowSpan: 0,
            outerWidthPx: 0,
            contentWidthPx: 0,
            padTopPx: 0,
            padBottomPx: 0,
            padLeftPx: 0,
            trackBox: null,
            requiredHeightPx: 0,
            outgoingTrackBreak: null,
            isGhost: true,
          });
          continue;
        }

        // 若该列已被此前行的跨行格覆盖（例如进入携带行对应的首行），跳过重复测量
        if (activeSpans.has(c)) {
          rowCells.push({
            colIndex: c,
            cellNode: cell,
            colSpan: 1,
            rowSpan: 0,
            outerWidthPx: 0,
            contentWidthPx: 0,
            padTopPx: 0,
            padBottomPx: 0,
            padLeftPx: 0,
            trackBox: null,
            requiredHeightPx: 0,
            outgoingTrackBreak: null,
            isGhost: true,
          });
          continue;
        }

        // 若本页在同列存在拆行续排且该格在上一页已全部排完（incomingCellBreaks 存在但本列为 null），渲染空续格
        if (incomingCellBreaks !== null && cellEnter === null) {
          const outerW = computeSpannedWidth(c, Math.max(1, cell.colSpan));
          const emptyTk: PlacedTrackBox = {
            boxId: allocPlacedBoxId('js-track-finished-cell'),
            kind: PlacedBoxKind.Track,
            node: cell,
            size: { nf: Math.max(6, outerW - cell.paddingPx.left - cell.paddingPx.right), Qd: 0 },
            enterBreak: null,
            outgoingBreak: null,
            exitReason: BlockExitReason.Normal,
            fieldFlags: EMPTY_FIELD_FLAGS,
            extraDependencies: [],
            minReusableHeightPx: 0,
            isDirty: false,
            children: [],
          };
          rowCells.push({
            colIndex: c,
            cellNode: cell,
            colSpan: Math.max(1, cell.colSpan),
            rowSpan: Math.max(1, cell.rowSpan),
            outerWidthPx: outerW,
            contentWidthPx: emptyTk.size.nf,
            padTopPx: cell.paddingPx.top,
            padBottomPx: cell.paddingPx.bottom,
            padLeftPx: cell.paddingPx.left,
            trackBox: emptyTk,
            requiredHeightPx: cell.paddingPx.top + cell.paddingPx.bottom,
            outgoingTrackBreak: null,
            isGhost: false,
          });
          continue;
        }

        const colSpan = Math.max(1, cell.colSpan);
        const rowSpan = Math.max(1, cell.rowSpan);
        const allowCellSplit = !row.keepTogether && !row.isHeader;
        const mRes = measureRealCell(
          cell,
          c,
          colSpan,
          rowSpan,
          cellEnter,
          Math.max(1, remHeightPx),
          rowForceBreak,
        );
        if (mRes.kind === 2) return { kind: 2 };
        if (mRes.kind === 1) {
          rowFailedToFit = true;
          extraDeps.push(...mRes.extraDeps, row);
          break;
        }
        if (!allowCellSplit && mRes.box.outgoingBreak !== null && !rowForceBreak) {
          rowFailedToFit = true;
          extraDeps.push(row);
          break;
        }

        const reqH = mRes.box.size.Qd + (mRes.padTopPx ?? 0) + (mRes.padBottomPx ?? 0);
        const outTkBreak = mRes.box.outgoingBreak as JsTrackBreakToken | null;
        cellOutgoingBreaks[c] = outTkBreak;

        if (rowSpan === 1) {
          singleSpanMaxH = Math.max(singleSpanMaxH, reqH);
          if (outTkBreak !== null) anySingleOrEndingSplit = true;
        }

        rowCells.push({
          colIndex: c,
          cellNode: cell,
          colSpan,
          rowSpan,
          outerWidthPx: mRes.outerWidthPx ?? 0,
          contentWidthPx: mRes.contentWidthPx ?? 0,
          padTopPx: mRes.padTopPx ?? 0,
          padBottomPx: mRes.padBottomPx ?? 0,
          padLeftPx: mRes.padLeftPx ?? 0,
          trackBox: mRes.box,
          requiredHeightPx: reqH,
          outgoingTrackBreak: outTkBreak,
          isGhost: false,
        });
      }

      if (rowFailedToFit) {
        nextRowIdx = rIdx;
        break;
      }

      // 计算在本行恰好结束的跨行格剩余高度需求（RHa - znc）
      let endingSpanNeedH = 0;
      for (const sp of activeSpans.values()) {
        if (sp.remainingRows === 1) {
          endingSpanNeedH = Math.max(endingSpanNeedH, sp.requiredHeightPx - sp.accumulatedHeightPx);
          if (sp.outgoingTrackBreak !== null) {
            anySingleOrEndingSplit = true;
            cellOutgoingBreaks[sp.colIndex] = sp.outgoingTrackBreak;
          }
        }
      }

      const prefH =
        row.preferredHeightPx !== null && row.preferredHeightPx !== undefined
          ? rowForceBreak
            ? Math.min(Math.max(0, remHeightPx), row.preferredHeightPx)
            : row.preferredHeightPx
          : 0;
      const rowHeightPx =
        row.heightRule === 2 && prefH > 0
          ? prefH
          : Math.max(singleSpanMaxH, endingSpanNeedH, prefH);

      if (usedHeightPx + rowHeightPx + cellSpacing > availableHeightPx + 0.5 && !rowForceBreak) {
        extraDeps.push(row);
        nextRowIdx = rIdx;
        break;
      }

      const currentPlannedIdx = plannedRows.length;
      plannedRows.push({
        rowNode: row,
        rowIndexInTable: rIdx,
        isRepeatedHeader: false,
        isCarriedRow: false,
        lockedHeightPx: rowHeightPx,
        cells: rowCells,
        spannedHeightByCol: new Map(),
        spannedRowCountByCol: new Map(),
      });
      usedHeightPx += rowHeightPx + cellSpacing;
      committedDataRows++;

      // 注册本行新开启的跨行主格
      for (const rc of rowCells) {
        if (!rc.isGhost && rc.rowSpan > 1 && rc.trackBox) {
          activeSpans.set(rc.colIndex, {
            colIndex: rc.colIndex,
            masterCell: rc.cellNode,
            colSpan: rc.colSpan,
            outerWidthPx: rc.outerWidthPx,
            contentWidthPx: rc.contentWidthPx,
            padTopPx: rc.padTopPx,
            padBottomPx: rc.padBottomPx,
            padLeftPx: rc.padLeftPx,
            remainingRows: rc.rowSpan,
            accumulatedHeightPx: 0,
            requiredHeightPx: rc.requiredHeightPx,
            trackBox: rc.trackBox,
            outgoingTrackBreak: rc.outgoingTrackBreak,
            ownerCommittedRowListIndex: currentPlannedIdx,
          });
        }
      }

      // 推进所有活跃跨行格在本行消耗的高度与行数（bQb）
      for (const [colKey, sp] of [...activeSpans.entries()]) {
        sp.accumulatedHeightPx += rowHeightPx;
        const ownerRow = plannedRows[sp.ownerCommittedRowListIndex];
        ownerRow.spannedHeightByCol.set(colKey, sp.accumulatedHeightPx);
        ownerRow.spannedRowCountByCol.set(
          colKey,
          (ownerRow.spannedRowCountByCol.get(colKey) ?? 0) + 1,
        );
        if (!anySingleOrEndingSplit) {
          sp.remainingRows--;
          if (sp.remainingRows <= 0) {
            activeSpans.delete(colKey);
          }
        }
      }

      if (anySingleOrEndingSplit) {
        // 本行内部发生了单元格跨页切分：下一页仍停留在 rIdx，并携带各列断点
        nextRowIdx = rIdx;
        nextRowCellBreaks = cellOutgoingBreaks;
        break;
      }
      nextRowIdx = rIdx + 1;
    }

    if (committedDataRows === 0) {
      return { kind: 1, extraDeps: [table, ...extraDeps] };
    }

    // 4. 页底活跃跨行格缺口补齐（oa = max(0, requiredHeight - accumulatedHeight)）
    let maxSpanDeficitPx = 0;
    for (const sp of activeSpans.values()) {
      maxSpanDeficitPx = Math.max(maxSpanDeficitPx, sp.requiredHeightPx - sp.accumulatedHeightPx);
    }
    if (maxSpanDeficitPx > 0) {
      const lastRowState = plannedRows[plannedRows.length - 1];
      lastRowState.lockedHeightPx += maxSpanDeficitPx;
      usedHeightPx += maxSpanDeficitPx;
      for (const [colKey, sp] of activeSpans.entries()) {
        sp.accumulatedHeightPx += maxSpanDeficitPx;
        const ownerRow = plannedRows[sp.ownerCommittedRowListIndex];
        ownerRow.spannedHeightByCol.set(colKey, sp.accumulatedHeightPx);
      }
    }

    // 5. 构建出站表格断点 `JsTableBreakToken`
    let outgoingTableBreak: JsTableBreakToken | null = null;
    if (nextRowIdx < rows.length || nextRowCellBreaks !== null) {
      const carriedOut: CarriedTableSpanSpec[] = [];
      for (const sp of activeSpans.values()) {
        if (sp.remainingRows > 0) {
          carriedOut.push({
            colIndex: sp.colIndex,
            masterCell: sp.masterCell,
            colSpan: sp.colSpan,
            remainingRows: sp.remainingRows,
            innerBreak: sp.outgoingTrackBreak,
          });
        }
      }
      const hasNonHeaderCommitted =
        Boolean(enterBreak?.hasCommittedDataRow) ||
        plannedRows.some((r) => !r.isRepeatedHeader && !r.isCarriedRow && !r.rowNode.isHeader);
      outgoingTableBreak = new JsTableBreakToken(
        table,
        nextRowIdx,
        nextRowCellBreaks,
        carriedOut,
        hasNonHeaderCommitted,
      );
    }

    // 6. Pass 2 (`ZOb` + `XOb` + `WOb`)：
    // 将 carriedRow 中的非 ghost 格合入首条真实数据行（`XOb`），应用单元格垂直对齐，并滤除所有 `isGhost` 槽（`WOb`）。
    const firstRealDataIdx = plannedRows.findIndex((r) => !r.isRepeatedHeader && !r.isCarriedRow);
    if (firstRealDataIdx > headerRowCountOnPage) {
      const targetDataRow = plannedRows[firstRealDataIdx];
      for (let k = headerRowCountOnPage; k < firstRealDataIdx; k++) {
        const carryRow = plannedRows[k];
        for (const cInfo of carryRow.cells) {
          if (!cInfo.isGhost) {
            targetDataRow.cells[cInfo.colIndex] = cInfo;
            const sh = carryRow.spannedHeightByCol.get(cInfo.colIndex);
            if (sh !== undefined) targetDataRow.spannedHeightByCol.set(cInfo.colIndex, sh);
            const sc = carryRow.spannedRowCountByCol.get(cInfo.colIndex);
            if (sc !== undefined) targetDataRow.spannedRowCountByCol.set(cInfo.colIndex, sc);
          }
        }
      }
      plannedRows.splice(headerRowCountOnPage, firstRealDataIdx - headerRowCountOnPage);
    }

    // 计算每一列在表格内的左边缘 X 偏移
    const colOffsetsX: number[] = [];
    let accX = cellSpacing;
    for (let c = 0; c < colCount; c++) {
      colOffsetsX.push(accX);
      accX += (effColWidths[c] ?? 0) + cellSpacing;
    }

    const rowEdges: BoxEdge<PlacedTableRowBox>[] = [];
    let rowCursorY = cellSpacing;

    for (let i = 0; i < plannedRows.length; i++) {
      const pr = plannedRows[i];
      const cellEdges: BoxEdge<PlacedTableCellBox>[] = [];

      for (const cInfo of pr.cells) {
        // WOb：移除所有幽灵占位格
        if (cInfo.isGhost || !cInfo.trackBox) continue;

        const spannedRowsOnPage = pr.spannedRowCountByCol.get(cInfo.colIndex) ?? 1;
        const cellBoxHeightPx =
          cInfo.rowSpan > 1
            ? (pr.spannedHeightByCol.get(cInfo.colIndex) ?? pr.lockedHeightPx) +
              cellSpacing * Math.max(0, spannedRowsOnPage - 1)
            : pr.lockedHeightPx;

        // tUg 垂直对齐补偿（0 = top, 1 = bottom, 2 = center）
        const innerNaturalH = cInfo.trackBox.size.Qd + cInfo.padTopPx + cInfo.padBottomPx;
        const extraSpace = Math.max(0, cellBoxHeightPx - innerNaturalH);
        const vAlign = cInfo.cellNode.verticalAlign ?? 0;
        const extraTop = vAlign === 1 ? extraSpace : vAlign === 2 ? extraSpace / 2 : 0;

        const cellBox: PlacedTableCellBox = {
          boxId: allocPlacedBoxId('js-cell'),
          kind: PlacedBoxKind.TableCell,
          node: cInfo.cellNode,
          size: { nf: cInfo.outerWidthPx, Qd: cellBoxHeightPx },
          enterBreak: null,
          outgoingBreak: cInfo.outgoingTrackBreak,
          exitReason: BlockExitReason.Normal,
          fieldFlags: cInfo.trackBox.fieldFlags,
          extraDependencies: cInfo.trackBox.extraDependencies,
          minReusableHeightPx: cellBoxHeightPx,
          isDirty: false,
          isGhost: false,
          rowSpanIndex: spannedRowsOnPage,
          children: [
            {
              position: { u: cInfo.padLeftPx, v: cInfo.padTopPx + extraTop },
              box: cInfo.trackBox,
            },
          ],
        };
        cellEdges.push({
          position: { u: colOffsetsX[cInfo.colIndex] ?? 0, v: 0 },
          box: cellBox,
        });
      }

      const rowBox: PlacedTableRowBox = {
        boxId: allocPlacedBoxId('js-row'),
        kind: PlacedBoxKind.TableRow,
        node: pr.rowNode,
        size: { nf: totalTableWidthPx, Qd: pr.lockedHeightPx },
        enterBreak: null,
        outgoingBreak: null,
        exitReason: BlockExitReason.Normal,
        fieldFlags: sumEdgeFlags(cellEdges),
        extraDependencies: [],
        minReusableHeightPx: pr.lockedHeightPx,
        isDirty: false,
        isRepeatedHeader: pr.isRepeatedHeader,
        isCarriedRow: pr.isCarriedRow,
        isLastFragmentOnPage: i === plannedRows.length - 1,
        children: cellEdges,
      };
      rowEdges.push({
        position: { u: 0, v: rowCursorY },
        box: rowBox,
      });
      rowCursorY += pr.lockedHeightPx + cellSpacing;
    }

    const tableBox: PlacedTableBox = {
      boxId: allocPlacedBoxId('js-table'),
      kind: PlacedBoxKind.Table,
      node: table,
      size: { nf: totalTableWidthPx, Qd: rowCursorY },
      enterBreak,
      outgoingBreak: outgoingTableBreak,
      exitReason: BlockExitReason.Normal,
      fieldFlags: sumEdgeFlags(rowEdges),
      extraDependencies: extraDeps,
      minReusableHeightPx: outgoingTableBreak === null ? rowCursorY : INFINITE_HEIGHT_PX,
      isDirty: false,
      children: rowEdges,
    };

    this.storeMemoizedSubBox({
      box: tableBox,
      columnWidth: columnWidthPx,
      availableHeight: availableHeightPx,
      forceBreak: params.forceBreak,
      allowPageBreakBefore: params.allowPageBreakBefore,
      isFollowedByContinuousSection: params.isFollowedByContinuousSection,
      lineNumStart: params.lineNumStart,
      lineNumCountBy: params.lineNumCountBy,
      nextLineNumber: params.lineNumStart,
      fieldCtx: params.fieldCtx,
    });

    return { kind: 0, box: tableBox, fromCache: false };
  }
}

interface ComposedBodyAndNotesAttempt {
  sectionEdges: BoxEdge<PlacedSectionBox>[];
  bodyHeightPx: number;
  separatorBox: PlacedFootnoteContainerBox | null;
  footnoteBox: PlacedFootnoteContainerBox | null;
  totalFootnoteHeightPx: number;
  outgoingPageBreak: JsPageBreakToken | null;
  extraDeps: AnyModelNode[];
}
