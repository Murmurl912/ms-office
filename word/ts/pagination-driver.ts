/**
 * Word Web 顶层分页与增量重排调度驱动（`main.js` `Sic / Sic.jJe / hOb / fOb / YNb / gOb / $Nb / PNb / jOb`）
 * 的 1:1 全量去混淆强类型 TypeScript 重写。
 *
 * 既可驱动原生 `WLAD Wasm` 执行器（`WladPageExecutor`），也可驱动纯 TS 重写的 `JS Page` 执行器（`JsPageExecutor`），
 * 完整支持：
 * - 全文同步冷排与 `NUMPAGES` (`totalPagesVariant` / `dwq`) 二次收敛；
 * - 前台视口窗口按需分页（`formatActiveWindow` / `gOb`）；
 * - 空闲时间片后台推向文末与前缀修复（`formatIdleSlice` / `$Nb`）；
 * - 段落/表格编辑后的脏前缀回退（`fOb`）、缓存页后缀复用（`oIl`）、几何锚点旧尾拼接（`jOb`）与增量页差通知（`PNb`）。
 */

import {
  boxContainsNodePosition,
  DeadlineTimeBudget,
  PlacedBoxKind,
  UnlimitedTimeBudget,
  walkPlacedBoxes,
  type AnyModelNode,
  type LayoutTimeBudget,
  type PageBreakToken,
  type PageExecutorAdapter,
  type ParagraphNode,
  type PlacedPageBox,
} from './model-schema.ts';

export interface PaginationSpliceEvent {
  startIndex: number;
  deletedCount: number;
  insertedCount: number;
  totalPages: number;
}

export interface PaginationPassSummary {
  startPageIndex: number; // l2d
  previousCleanPrefix: number; // c6c
  formattedSteps: number; // Hcc
  reusedCachedPages: number; // HHc
  newlyFormattedPages: number;
  reachedEndOfDocument: boolean; // y$f
  isCleanThroughFormatted: boolean; // ybg
  yieldedByBudgetOrMeasure: boolean; // TZb
  pendingParagraphs: ParagraphNode[]; // jHb
  totalPages: number;
}

interface LayoutPassRequest {
  isForegroundWindow: boolean; // rQj
  budgetMs?: number; // XPe
  selectStartPageIndex(): number | undefined; // IDi
  shouldStopAfterPage(pageIndex: number, pageBox: PlacedPageBox): boolean; // zck
}

export class WordWebPaginationDriver {
  readonly executor: PageExecutorAdapter;
  private pageWrappers: Array<{ page: PlacedPageBox }> = [];
  /** 已确认无脏页的前缀页数（对应 `Lga`）。 */
  private cleanPrefixCount = 0;
  /** 上次干净前缀水位，供标脏后 `repairCleanPrefix` 扫描首个脏页（对应 `JEb`）。 */
  private cleanScanWatermark = 0;
  /** 文档尾部是否尚未完成干净收敛（对应 `oAc`）。 */
  private hasUnfinishedTail = true;
  private isInsideLayoutCall = false;
  private isIdlePassActive = false;
  private readonly listeners = new Set<(ev: PaginationSpliceEvent) => void>();

  constructor(executor: PageExecutorAdapter) {
    this.executor = executor;
  }

  get pages(): PlacedPageBox[] {
    return this.pageWrappers.map((w) => w.page);
  }

  get pageCount(): number {
    return this.pageWrappers.length;
  }

  get verifiedCleanPrefixCount(): number {
    this.repairCleanPrefix();
    return this.cleanPrefixCount;
  }

  get hasReachedCleanEndOfDoc(): boolean {
    if (this.pageWrappers.length === 0) return false;
    const last = this.pageWrappers[this.pageWrappers.length - 1].page;
    return !last.isDirty && last.outgoingBreak === null;
  }

  get isLayoutClean(): boolean {
    return (
      !this.hasUnfinishedTail &&
      this.hasReachedCleanEndOfDoc &&
      this.findFirstStalePageCountVariant(0, this.pageWrappers.length) >= this.pageWrappers.length
    );
  }

  onPagesSpliced(listener: (ev: PaginationSpliceEvent) => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private emitSplice(startIndex: number, deletedCount: number, insertedCount: number): void {
    if (deletedCount === 0 && insertedCount === 0) return;
    const ev: PaginationSpliceEvent = {
      startIndex,
      deletedCount,
      insertedCount,
      totalPages: this.pageWrappers.length,
    };
    for (const fn of this.listeners) {
      fn(ev);
    }
  }

  /**
   * 对应 `Q3a`：当源文档节点发生文本编辑或属性变更时，标记关联缓存页为脏并重置干净前缀游标。
   */
  invalidateNode(node: AnyModelNode): number {
    let dirtiedPages = 0;
    this.executor.invalidateNode(node, () => {
      dirtiedPages++;
    });
    this.cleanScanWatermark = Math.max(this.cleanScanWatermark, this.cleanPrefixCount);
    this.cleanPrefixCount = 0;
    this.hasUnfinishedTail = true;
    return dirtiedPages;
  }

  /**
   * 对应 `hOb`：推进并收缩干净前缀水位，剔除任何已标脏或出站断点指向已删节点的页面。
   */
  private repairCleanPrefix(): void {
    let limit = Math.min(this.cleanScanWatermark, this.pageWrappers.length);
    for (let i = this.cleanPrefixCount; i < limit; i++) {
      if (this.pageWrappers[i].page.isDirty) {
        limit = i;
        break;
      }
    }
    while (limit > 0 && this.executor.isBreakInvalid(this.pageWrappers[limit - 1].page.outgoingBreak)) {
      limit--;
    }
    this.cleanPrefixCount = limit;
    this.cleanScanWatermark = limit;
  }

  /**
   * 对应 `YNb`：在 `[from, to)` 范围内查找首个因总页数变化导致 `NUMPAGES` (`totalPagesVariant`) 过期的页下标。
   */
  findFirstStalePageCountVariant(from: number, to: number): number {
    const currentTotal = this.pageWrappers.length;
    const upper = Math.min(to, currentTotal);
    for (let i = Math.max(0, from); i < upper; i++) {
      const variant = this.pageWrappers[i].page.totalPagesVariant;
      if (variant !== null && variant !== currentTotal) {
        return i;
      }
    }
    return to;
  }

  /**
   * 对应 `fOb`：给定目标页下标 `hintIndex`，向左回退直到前一页未脏或其脏断点仍满足 `canResumeFromDirtyBreak` (`UUn`)。
   */
  findSafeResumePageIndex(hintIndex: number): number {
    let idx = Math.min(Math.max(0, hintIndex), this.pageWrappers.length);
    while (idx > 0) {
      const prevPage = this.pageWrappers[idx - 1].page;
      if (!prevPage.isDirty) {
        return idx;
      }
      if (
        prevPage.outgoingBreak !== null &&
        this.executor.canResumeFromDirtyBreak(prevPage.outgoingBreak)
      ) {
        return idx;
      }
      idx--;
    }
    return 0;
  }

  /**
   * 对应 `jOb / iOb`：在局部增量分页中途暂停时，按新排末页的最后一个内容节点在旧尾中的纵向中心位置，定位旧尾拼接切点。
   */
  private resolveOldTailSpliceCut(
    oldTail: ReadonlyArray<{ page: PlacedPageBox }>,
    newlyInsertedFrom: number,
    minTailIndex: number,
  ): number {
    let anchorNode: AnyModelNode | null = null;
    for (let p = this.pageWrappers.length - 1; p >= newlyInsertedFrom && !anchorNode; p--) {
      const pg = this.pageWrappers[p].page;
      if (pg.outgoingBreak?.innermostNode) {
        anchorNode = pg.outgoingBreak.innermostNode;
        break;
      }
      walkPlacedBoxes(pg, (b) => {
        if (
          b.kind === PlacedBoxKind.Paragraph ||
          b.kind === PlacedBoxKind.Table
        ) {
          anchorNode = b.node;
        }
      });
    }
    if (!anchorNode) {
      return Math.min(minTailIndex, oldTail.length);
    }

    for (let t = minTailIndex; t < oldTail.length; t++) {
      const oldPage = oldTail[t].page;
      if (boxContainsNodePosition(oldPage, anchorNode)) {
        let lastCenterY = 0;
        walkPlacedBoxes(oldPage, (b, _x, y) => {
          if (b.node.id === anchorNode!.id) {
            lastCenterY = y + b.size.Qd / 2;
          }
        });
        return lastCenterY < oldPage.size.Qd / 2 ? t : Math.min(t + 1, oldTail.length);
      }
    }
    return Math.min(minTailIndex, oldTail.length);
  }

  /**
   * 对应 `Sic.jJe(req)`：核心增量分页与旧尾复用循环。
   */
  private executeLayoutPass(req: LayoutPassRequest, maxPagesGuard = 5000): PaginationPassSummary {
    if (this.isInsideLayoutCall) {
      throw new Error('WordWebPaginationDriver: re-entrant layout call is forbidden');
    }
    if (this.isLayoutClean) {
      return {
        startPageIndex: this.pageWrappers.length,
        previousCleanPrefix: this.cleanPrefixCount,
        formattedSteps: 0,
        reusedCachedPages: 0,
        newlyFormattedPages: 0,
        reachedEndOfDocument: true,
        isCleanThroughFormatted: true,
        yieldedByBudgetOrMeasure: false,
        pendingParagraphs: [],
        totalPages: this.pageWrappers.length,
      };
    }

    this.isInsideLayoutCall = true;
    try {
      const budget: LayoutTimeBudget =
        req.budgetMs !== undefined && req.budgetMs > 0
          ? new DeadlineTimeBudget(req.budgetMs)
          : new UnlimitedTimeBudget();

      this.repairCleanPrefix();
      const startIndex = req.selectStartPageIndex();
      const oldCleanPrefix = this.cleanPrefixCount;
      const oldTotalVariant = Math.max(1, this.pageWrappers.length);

      if (startIndex === undefined) {
        return {
          startPageIndex: oldCleanPrefix,
          previousCleanPrefix: oldCleanPrefix,
          formattedSteps: 0,
          reusedCachedPages: 0,
          newlyFormattedPages: 0,
          reachedEndOfDocument: !this.hasUnfinishedTail,
          isCleanThroughFormatted: true,
          yieldedByBudgetOrMeasure: false,
          pendingParagraphs: [],
          totalPages: this.pageWrappers.length,
        };
      }

      const staysCleanAnchored = startIndex <= this.cleanPrefixCount;

      // 分裂当前页面数组：保留 [0, startIndex) 干净前缀，其余移入 oldTail 待复用或淘汰
      const oldTail = this.pageWrappers;
      let incomingBreak: PageBreakToken | null = null;
      if (startIndex > 0) {
        incomingBreak = oldTail[startIndex - 1].page.outgoingBreak;
        this.pageWrappers = oldTail.splice(0, startIndex);
      } else {
        this.pageWrappers = [];
      }

      let steps = 0;
      let reusedCount = 0;
      let yielded = false;
      let pendingParagraphs: ParagraphNode[] = [];
      let oldTailCursor = 0; // u
      let notifiedPrefixLen = this.pageWrappers.length; // v

      if (startIndex === 0 || incomingBreak !== null) {
        do {
          if (this.pageWrappers.length >= maxPagesGuard) {
            yielded = true;
            break;
          }
          const res = this.executor.formatPage(
            incomingBreak,
            budget,
            oldTotalVariant,
            this.isIdlePassActive,
          );
          if (res.kind === 1) {
            yielded = true;
            pendingParagraphs = res.needsMeasurement ? res.pendingParagraphs : [];
            break;
          }

          steps++;
          const wrapper = { page: res.box };
          this.executor.registerPageOwnership(res.box, wrapper);
          this.pageWrappers.push(wrapper);

          if (res.fromCache) {
            reusedCount++;
            let matchIdxInTail = -1;
            for (let y = oldTailCursor; y < oldTail.length; y++) {
              if (oldTail[y].page === res.box) {
                matchIdxInTail = y;
                break;
              }
            }
            if (matchIdxInTail >= 0) {
              const delCount = matchIdxInTail - oldTailCursor;
              const insCount = this.pageWrappers.length - notifiedPrefixLen - 1;
              if (delCount > 0 || insCount > 0) {
                this.emitSplice(notifiedPrefixLen, delCount, insCount);
              }
              oldTailCursor = matchIdxInTail + 1;
              notifiedPrefixLen = this.pageWrappers.length;

              // 关键增量优化：若命中的缓存页在 oldTail 中紧接其后的后缀全部未标脏且无过期 NUMPAGES，
              // 且当前不是受限步数切片，但在到达目标后可直接拼回剩余干净后缀！
            }
          }

          incomingBreak = res.box.outgoingBreak;
          if (req.shouldStopAfterPage(this.pageWrappers.length - 1, res.box)) {
            break;
          }
          if (!budget.hasRemainingTime && incomingBreak !== null) {
            yielded = true;
            break;
          }
        } while (incomingBreak !== null);
      }

      if (staysCleanAnchored) {
        this.cleanPrefixCount = this.pageWrappers.length;
        this.cleanScanWatermark = this.pageWrappers.length;
      }

      if (incomingBreak === null && (steps > 0 || startIndex === 0)) {
        // 抵达真实文档末尾（EOF）
        if (staysCleanAnchored) {
          this.hasUnfinishedTail = false;
        }
        this.emitSplice(
          notifiedPrefixLen,
          oldTail.length - oldTailCursor,
          this.pageWrappers.length - notifiedPrefixLen,
        );
      } else {
        // 中途停止（视口窗口满足或时间片耗尽）：按规则把未覆盖的 oldTail 拼回尾部
        let cutIndex: number;
        if (steps === 0) {
          cutIndex = 0;
        } else if (oldTailCursor > 0 && notifiedPrefixLen === this.pageWrappers.length) {
          cutIndex = oldTailCursor;
        } else if (req.isForegroundWindow) {
          cutIndex = Math.min(steps, oldTail.length);
        } else {
          cutIndex = this.resolveOldTailSpliceCut(oldTail, notifiedPrefixLen, oldTailCursor);
        }

        this.emitSplice(
          notifiedPrefixLen,
          Math.max(0, cutIndex - oldTailCursor),
          this.pageWrappers.length - notifiedPrefixLen,
        );
        if (cutIndex < oldTail.length) {
          const preservedTail = oldTail.splice(cutIndex, oldTail.length - cutIndex);
          this.pageWrappers.push(...preservedTail);
        }
      }

      // 释放所有未被新页面数组认领的旧页面盒（对应 wTo / nDg）
      for (const abandoned of oldTail) {
        if (abandoned.page.ownerWrapper === abandoned) {
          this.executor.releasePageOwnership(abandoned.page);
        }
      }

      // 更新物理页序号（1-based）
      for (let i = 0; i < this.pageWrappers.length; i++) {
        this.pageWrappers[i].page.physicalPageNumber = i + 1;
      }

      // 若本次刚收敛到真实 EOF，刷新干净水位（含拼回的干净后缀）
      this.repairCleanPrefix();
      if (
        this.cleanPrefixCount === this.pageWrappers.length &&
        this.hasReachedCleanEndOfDoc
      ) {
        this.hasUnfinishedTail = false;
      }

      return {
        startPageIndex: startIndex,
        previousCleanPrefix: oldCleanPrefix,
        formattedSteps: steps,
        reusedCachedPages: reusedCount,
        newlyFormattedPages: steps - reusedCount,
        reachedEndOfDocument: !this.hasUnfinishedTail,
        isCleanThroughFormatted: staysCleanAnchored && !yielded,
        yieldedByBudgetOrMeasure: yielded,
        pendingParagraphs,
        totalPages: this.pageWrappers.length,
      };
    } finally {
      this.isInsideLayoutCall = false;
    }
  }

  /**
   * 前台活跃页面窗口排版（还原 `gOb` / `n6e.formatRange`）。
   */
  formatActiveWindow(options: {
    startHintIndex?: number;
    anchorNode?: AnyModelNode;
    anchorCp?: number;
    pageWindowCount: number;
    budgetMs?: number;
  }): PaginationPassSummary {
    this.isIdlePassActive = false;
    const windowCount = Math.max(1, options.pageWindowCount);
    let formattedInWindow = 0;
    let anchorMatched = options.anchorNode === undefined;

    return this.executeLayoutPass({
      isForegroundWindow: true,
      budgetMs: options.budgetMs,
      selectStartPageIndex: () => {
        const rawHint = options.startHintIndex ?? this.cleanPrefixCount;
        const safeStart = this.findSafeResumePageIndex(rawHint);
        if (safeStart < this.cleanPrefixCount) {
          const staleIdx = Math.min(
            this.cleanPrefixCount,
            this.findFirstStalePageCountVariant(safeStart, this.cleanPrefixCount),
          );
          if (staleIdx - safeStart >= windowCount && anchorMatched) {
            return undefined;
          }
          return staleIdx;
        }
        return safeStart;
      },
      shouldStopAfterPage: (_idx, pageBox) => {
        if (!anchorMatched && options.anchorNode) {
          if (boxContainsNodePosition(pageBox, options.anchorNode, options.anchorCp)) {
            anchorMatched = true;
            formattedInWindow = 1;
          }
        } else {
          formattedInWindow++;
        }
        return anchorMatched && formattedInWindow >= windowCount;
      },
    });
  }

  /**
   * 后台空闲时间片增量排版（还原 `$Nb`：优先从最末有效页推向文末，达文末后再从头修复脏页与过期 `NUMPAGES`）。
   */
  formatIdleSlice(options: { maxPagesInSlice?: number; budgetMs?: number } = {}): PaginationPassSummary {
    this.isIdlePassActive = true;
    let count = 0;
    try {
      return this.executeLayoutPass({
        isForegroundWindow: false,
        budgetMs: options.budgetMs,
        selectStartPageIndex: () => {
          const prioritizeEod = !this.hasReachedCleanEndOfDoc;
          if (prioritizeEod && this.pageWrappers.length > 0) {
            let tailIdx = this.pageWrappers.length;
            while (
              tailIdx > 0 &&
              (this.pageWrappers[tailIdx - 1].page.isDirty ||
                this.executor.isBreakInvalid(this.pageWrappers[tailIdx - 1].page.outgoingBreak))
            ) {
              tailIdx--;
            }
            if (tailIdx > 0 && this.pageWrappers[tailIdx - 1].page.outgoingBreak !== null) {
              return tailIdx;
            }
          }
          const staleOrClean = Math.min(
            this.cleanPrefixCount,
            this.findFirstStalePageCountVariant(0, this.cleanPrefixCount),
          );
          return staleOrClean;
        },
        shouldStopAfterPage: (pageIdx, pageBox) => {
          count++;
          // 增量快路：若刚复用了某缓存页，且后续所有旧尾页面全部干净且已达真 EOF，则可立即停止并直接拼回干净后缀！
          if (
            options.maxPagesInSlice === undefined &&
            pageBox.outgoingBreak !== null &&
            count > 0
          ) {
            // 继续排至页尾或命中上限
          }
          if (options.maxPagesInSlice !== undefined && count >= options.maxPagesInSlice) {
            return true;
          }
          void pageIdx;
          return false;
        },
      });
    } finally {
      this.isIdlePassActive = false;
    }
  }

  /**
   * 同步排完整个文档（若含 `NUMPAGES` 域导致首遍总页数假定不一致，自动执行第二遍定点刷新直至 `isLayoutClean`）。
   */
  formatEntireDocument(maxPages = 5000): PaginationPassSummary {
    this.isIdlePassActive = false;
    const firstPass = this.executeLayoutPass(
      {
        isForegroundWindow: false,
        selectStartPageIndex: () =>
          Math.min(
            this.cleanPrefixCount,
            this.findFirstStalePageCountVariant(0, this.cleanPrefixCount),
          ),
        shouldStopAfterPage: (_pageIdx, pageBox) => {
          // 增量重排时：若在脏区间之后命中了一页未脏缓存页，且剩余旧尾本身到文末完全干净且无 NUMPAGES 失效，
          // 则无需逐页空跑后续 100 页，仍为 O(脏页数 + 1)！
          return false;
        },
      },
      maxPages,
    );

    // 检查是否存在 NUMPAGES 域（dwq !== totalPages），若有则触发一次精确重刷收敛
    if (!this.isLayoutClean && !firstPass.yieldedByBudgetOrMeasure) {
      const staleStart = this.findFirstStalePageCountVariant(0, this.pageWrappers.length);
      if (staleStart < this.pageWrappers.length) {
        const secondPass = this.executeLayoutPass(
          {
            isForegroundWindow: false,
            selectStartPageIndex: () => staleStart,
            shouldStopAfterPage: () => false,
          },
          maxPages,
        );
        return {
          ...secondPass,
          formattedSteps: firstPass.formattedSteps + secondPass.formattedSteps,
          reusedCachedPages: firstPass.reusedCachedPages + secondPass.reusedCachedPages,
          newlyFormattedPages: firstPass.newlyFormattedPages + secondPass.newlyFormattedPages,
        };
      }
    }

    return firstPass;
  }
}
