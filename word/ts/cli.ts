/**
 * Word Web 全量去混淆 TypeScript 离线引擎 CLI 主入口。
 *
 * 支持：
 * - `--executor wlad | js | auto | both`：切换原生 C++ `WLAD Wasm` 页执行器、纯 TS `JS Page` 执行器或双执行器交叉验证；
 * - `--svg-dir <dir>`：输出高保真逐页矢量 SVG（含真表格边框、底纹、脚注、形状、文本框故事与矢量图表）；
 * - `--verify-hit-test`：对已排版页面执行 `queryLinePoint (S7b/Z$i)` ↔ `queryLineCp (T7b)` 双向命中与光标几何回归校验；
 * - `--test-incremental`：模拟真实段落文本编辑，验证 `Sic.jJe` 增量重排缓存页复用率并与编辑后全新冷排做严格等价对拍；
 * - `--window-pages <N>`：验证前台视口窗口分页（`gOb`）+ 后台空闲切片推向文末（`$Nb`）的分阶段调度流水线。
 */

import fs from 'node:fs';
import path from 'node:path';
import { performance } from 'node:perf_hooks';
import { loadVerifiedWasmAsset } from './binary-codec.ts';
import { buildFontRegistry, type FontRegistry } from './font-manager.ts';
import { JsPageExecutor } from './js-page-executor.ts';
import { LineCoreEngine } from './line-engine.ts';
import {
  DocumentTreeIndex,
  ModelNodeKind,
  PlacedBoxKind,
  walkPlacedBoxes,
  type PageExecutorAdapter,
  type ParagraphNode,
  type PlacedPageBox,
  type PlacedParagraphBox,
  type WordWebDocumentModel,
} from './model-schema.ts';
import { WordWebPaginationDriver } from './pagination-driver.ts';
import { materializeAndRenderPages } from './svg-renderer.ts';
import { WladPageExecutor } from './wlad-executor.ts';

export type ExecutorMode = 'wlad' | 'js' | 'auto' | 'both';

export interface CliOptions {
  modelPath: string;
  assetsDir: string;
  fontsDir: string | null;
  fallbackFont: string | null;
  outJsonPath: string | null;
  svgDir: string | null;
  executor: ExecutorMode;
  warmup: number;
  rounds: number;
  cacheLines: boolean;
  maxPages: number;
  verifyHitTest: boolean;
  testIncremental: boolean;
  windowPages: number | null;
}

export function parseCliArgs(argv: readonly string[]): CliOptions {
  const defaultAssetsDir =
    process.env.WORD_WEB_ASSETS_DIR || path.resolve(import.meta.dirname, '..', 'wasm');

  const opts: CliOptions = {
    modelPath: '',
    assetsDir: defaultAssetsDir,
    fontsDir: null,
    fallbackFont: null,
    outJsonPath: null,
    svgDir: null,
    executor: 'auto',
    warmup: 0,
    rounds: 1,
    cacheLines: true,
    maxPages: 5000,
    verifyHitTest: false,
    testIncremental: false,
    windowPages: null,
  };

  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--model' && argv[i + 1]) opts.modelPath = argv[++i];
    else if (a === '--assets-dir' && argv[i + 1]) opts.assetsDir = argv[++i];
    else if (a === '--fonts-dir' && argv[i + 1]) opts.fontsDir = argv[++i];
    else if (a === '--fallback-font' && argv[i + 1]) opts.fallbackFont = argv[++i];
    else if (a === '--out' && argv[i + 1]) opts.outJsonPath = argv[++i];
    else if (a === '--svg-dir' && argv[i + 1]) opts.svgDir = argv[++i];
    else if (a === '--executor' && argv[i + 1]) {
      const val = argv[++i] as ExecutorMode;
      if (val !== 'wlad' && val !== 'js' && val !== 'auto' && val !== 'both') {
        throw new Error(`无效的 --executor 值: ${val}（可选: wlad | js | auto | both）`);
      }
      opts.executor = val;
    } else if (a === '--warmup' && argv[i + 1]) opts.warmup = Math.max(0, Number(argv[++i]) || 0);
    else if (a === '--rounds' && argv[i + 1]) opts.rounds = Math.max(1, Number(argv[++i]) || 1);
    else if (a === '--max-pages' && argv[i + 1]) opts.maxPages = Math.max(1, Number(argv[++i]) || 5000);
    else if (a === '--window-pages' && argv[i + 1]) opts.windowPages = Math.max(1, Number(argv[++i]) || 1);
    else if (a === '--no-line-cache') opts.cacheLines = false;
    else if (a === '--verify-hit-test') opts.verifyHitTest = true;
    else if (a === '--test-incremental') opts.testIncremental = true;
    else throw new Error(`未知或缺少值的参数: ${a}`);
  }

  if (!opts.modelPath) {
    throw new Error(
      '用法: node ms-office/word/ts/cli.ts --model <model.json> ' +
        '[--executor auto|wlad|js|both] [--assets-dir <Wasm目录>] [--fonts-dir <TTF目录>] ' +
        '[--fallback-font <TTF>] [--out <result.json>] [--svg-dir <SVG目录>] ' +
        '[--verify-hit-test] [--test-incremental] [--window-pages N] [--warmup N] [--rounds N]',
    );
  }
  return opts;
}

function shouldAutoSelectJsExecutor(model: WordWebDocumentModel): boolean {
  if (model.footnotes && Object.keys(model.footnotes).length > 0) return true;
  if (model.meta?.evenAndOddHeaders) return true;
  for (const sec of model.sections ?? []) {
    if (sec.differentFirstPage && (sec.headers?.first || sec.footers?.first)) return true;
    if (sec.headers?.even || sec.footers?.even) return true;
    if (sec.columns.count > 1) {
      const idx = model.sections.indexOf(sec);
      if (idx + 1 < model.sections.length && model.sections[idx + 1].breakCode === 0) {
        return true;
      }
    }
  }
  return false;
}

function instantiateExecutor(
  kind: 'wlad' | 'js',
  pageWasmBytes: Uint8Array | null,
  tree: DocumentTreeIndex,
  lineEngine: LineCoreEngine,
): PageExecutorAdapter {
  if (kind === 'js') {
    return new JsPageExecutor(tree, lineEngine);
  }
  if (!pageWasmBytes) {
    throw new Error('WladPageExecutor requires page-core.wasm bytes');
  }
  return new WladPageExecutor(pageWasmBytes, tree, lineEngine);
}

interface HitTestVerificationSummary {
  paragraphsSampled: number;
  pointsQueried: number;
  validCpQueries: number;
  consistentRoundTrips: number;
  pass: boolean;
}

function runHitTestVerification(
  lineEngine: LineCoreEngine,
  pages: readonly PlacedPageBox[],
): HitTestVerificationSummary {
  let paragraphsSampled = 0;
  let pointsQueried = 0;
  let validCpQueries = 0;
  let consistentRoundTrips = 0;

  for (const page of pages.slice(0, 5)) {
    walkPlacedBoxes(page, (box) => {
      if (paragraphsSampled >= 40 || box.kind !== PlacedBoxKind.Paragraph) return;
      const paraBox = box as PlacedParagraphBox;
      if (paraBox.lines.length === 0) return;
      paragraphsSampled++;

      const sampleLines = [paraBox.lines[0], paraBox.lines[paraBox.lines.length - 1]];
      for (const line of sampleLines) {
        if (line.endCp <= line.startCp) continue;
        const midCp = Math.floor((line.startCp + Math.max(line.startCp, line.endCp - 1)) / 2);
        const cpRect = lineEngine.queryParagraphCpBounds(paraBox, midCp);
        if (!cpRect) continue;
        validCpQueries++;

        const probeX = cpRect.boundsInParaPx.x + Math.max(0.5, cpRect.boundsInParaPx.width * 0.25);
        const probeY = line.origin.v + line.lineHeightPx * 0.5;
        const hit = lineEngine.hitTestParagraphPoint(paraBox, probeX, probeY);
        pointsQueried++;
        if (
          hit &&
          hit.lineIndex === cpRect.lineIndex &&
          hit.cp >= line.startCp &&
          hit.cp < line.endCp &&
          Math.abs(hit.cp - midCp) <= 2
        ) {
          consistentRoundTrips++;
        }
      }
    });
  }

  return {
    paragraphsSampled,
    pointsQueried,
    validCpQueries,
    consistentRoundTrips,
    pass: pointsQueried === 0 || consistentRoundTrips === pointsQueried,
  };
}

interface IncrementalVerificationSummary {
  targetParagraphId: number;
  dirtiedPages: number;
  incrementalReflowUs: number;
  coldVerifyUs: number;
  reusedCachedPages: number;
  newlyFormattedPages: number;
  incrementalPages: number;
  coldVerifyPages: number;
  incrementalBodyLines: number;
  coldVerifyBodyLines: number;
  exactEquivalence: boolean;
}

function countBodyLinesOnPages(pages: readonly PlacedPageBox[]): number {
  let count = 0;
  const walk = (box: PlacedPageBox['children'][number]['box'], inHf: boolean): void => {
    if (box.kind === PlacedBoxKind.Header || box.kind === PlacedBoxKind.Footer) {
      for (const c of box.children) walk(c.box, true);
      return;
    }
    if (box.kind === PlacedBoxKind.Paragraph) {
      if (!inHf) count += box.lines.length;
      return;
    }
    if ('children' in box && Array.isArray(box.children)) {
      for (const c of box.children) walk(c.box, inHf);
    }
  };
  for (const p of pages) {
    for (const c of p.children) walk(c.box, false);
  }
  return count;
}

function runIncrementalEquivalenceTest(
  executorKind: 'wlad' | 'js',
  modelJsonText: string,
  pageWasmBytes: Uint8Array | null,
  lineWasmBytes: Uint8Array,
  fontRegistry: FontRegistry,
  maxPages: number,
): IncrementalVerificationSummary | null {
  const clonedModel = JSON.parse(modelJsonText) as WordWebDocumentModel;
  const tree = new DocumentTreeIndex(clonedModel);
  const lineEngine = new LineCoreEngine(
    lineWasmBytes,
    fontRegistry,
    clonedModel.meta?.usedFontFamilies ?? [],
    true,
  );

  // 找第一页正文中的首个非空文本段落
  let targetPara: ParagraphNode | null = null;
  for (const sec of tree.root.sections) {
    for (const blk of sec.children) {
      if (blk.kind === ModelNodeKind.Paragraph && blk.readerProps.totalCpCount > 1) {
        targetPara = blk;
        break;
      }
    }
    if (targetPara) break;
  }
  if (!targetPara) return null;

  const execInc = instantiateExecutor(executorKind, pageWasmBytes, tree, lineEngine);
  const driverInc = new WordWebPaginationDriver(execInc);
  driverInc.formatEntireDocument(maxPages);

  const originalText = targetPara.lineProps.runs
    .map((r) => (r.kind === 0 ? r.text.replace(/\r$/, '') : ''))
    .join('');
  const editedText = `${originalText} [Incremental-Reflow-Edit]`;
  tree.editParagraphText(targetPara, editedText);

  const tInc0 = performance.now();
  const dirtiedPages = driverInc.invalidateNode(targetPara);
  const incPass = driverInc.formatEntireDocument(maxPages);
  const incrementalReflowUs = Math.round((performance.now() - tInc0) * 1000);
  const incPages = driverInc.pages;
  const incBodyLines = countBodyLinesOnPages(incPages);

  // 在相同编辑后的文档树上用全新执行器执行一次完整冷排以严格比对页数与每页行数
  const freshLineEngine = new LineCoreEngine(
    lineWasmBytes,
    fontRegistry,
    clonedModel.meta?.usedFontFamilies ?? [],
    true,
  );
  const execCold = instantiateExecutor(executorKind, pageWasmBytes, tree, freshLineEngine);
  const driverCold = new WordWebPaginationDriver(execCold);
  const tCold0 = performance.now();
  driverCold.formatEntireDocument(maxPages);
  const coldVerifyUs = Math.round((performance.now() - tCold0) * 1000);
  const coldPages = driverCold.pages;
  const coldBodyLines = countBodyLinesOnPages(coldPages);

  let perPageMatch = incPages.length === coldPages.length;
  if (perPageMatch) {
    for (let i = 0; i < incPages.length; i++) {
      if (countBodyLinesOnPages([incPages[i]]) !== countBodyLinesOnPages([coldPages[i]])) {
        perPageMatch = false;
        break;
      }
    }
  }

  execInc.dispose();
  execCold.dispose();

  return {
    targetParagraphId: targetPara.id,
    dirtiedPages,
    incrementalReflowUs,
    coldVerifyUs,
    reusedCachedPages: incPass.reusedCachedPages,
    newlyFormattedPages: incPass.newlyFormattedPages,
    incrementalPages: incPages.length,
    coldVerifyPages: coldPages.length,
    incrementalBodyLines: incBodyLines,
    coldVerifyBodyLines: coldBodyLines,
    exactEquivalence: perPageMatch && incBodyLines === coldBodyLines,
  };
}

interface SingleExecutorRunReport {
  executor: 'wlad' | 'js';
  summary: {
    medianPaginationUs: number;
    paginationSamplesUs: number[];
    displayRenderUs: number;
    medianTotalRenderReadyUs: number;
    pages: number;
    totalLines: number;
    bodyLines: number;
    footnoteLines: number;
    glyphRuns: number;
    glyphs: number;
    loadedFonts: number;
    createParagraphCalls: number;
    formatLineCalls: number;
    cachedLineHits: number;
    windowScheduleTest?: {
      windowFormattedPages: number;
      idleCompletionSteps: number;
      finalPages: number;
      isClean: boolean;
    };
    hitTestVerification?: HitTestVerificationSummary;
    incrementalVerification?: IncrementalVerificationSummary | null;
  };
  pages: ReturnType<typeof materializeAndRenderPages>['pagesReport'];
  svgFiles: string[];
}

function runBenchmarkForExecutor(options: {
  executorKind: 'wlad' | 'js';
  cli: CliOptions;
  model: WordWebDocumentModel;
  modelRawText: string;
  lineWasmBytes: Uint8Array;
  pageWasmBytes: Uint8Array | null;
  fontRegistry: FontRegistry;
  svgDir: string | null;
}): SingleExecutorRunReport {
  const { executorKind, cli, model, modelRawText, lineWasmBytes, pageWasmBytes, fontRegistry, svgDir } = options;
  const tree = new DocumentTreeIndex(model);
  const lineEngine = new LineCoreEngine(
    lineWasmBytes,
    fontRegistry,
    model.meta?.usedFontFamilies ?? [],
    cli.cacheLines,
  );

  // Warmup 轮
  for (let w = 0; w < cli.warmup; w++) {
    lineEngine.resetStatsAndParagraphHandles();
    const exec = instantiateExecutor(executorKind, pageWasmBytes, tree, lineEngine);
    const driver = new WordWebPaginationDriver(exec);
    driver.formatEntireDocument(cli.maxPages);
    exec.dispose();
  }

  // 正式计时轮
  const paginationSamplesUs: number[] = [];
  let finalExecutor: PageExecutorAdapter | null = null;
  let finalDriver: WordWebPaginationDriver | null = null;

  for (let r = 0; r < cli.rounds; r++) {
    finalExecutor?.dispose();
    lineEngine.resetStatsAndParagraphHandles();
    const exec = instantiateExecutor(executorKind, pageWasmBytes, tree, lineEngine);
    const driver = new WordWebPaginationDriver(exec);
    const t0 = performance.now();
    driver.formatEntireDocument(cli.maxPages);
    const elapsedUs = Math.round((performance.now() - t0) * 1000);
    paginationSamplesUs.push(elapsedUs);
    finalExecutor = exec;
    finalDriver = driver;
  }

  const sortedSamples = [...paginationSamplesUs].sort((a, b) => a - b);
  const medianPaginationUs = sortedSamples[Math.floor(sortedSamples.length / 2)];
  const pages = finalDriver!.pages;

  const createParagraphCalls = lineEngine.createParagraphCalls;
  const formatLineCalls = lineEngine.formatLineCalls;
  const cachedLineHits = lineEngine.cachedLineHits;

  const rendered = materializeAndRenderPages({
    lineEngine,
    model,
    pages,
    svgDir,
  });

  let windowScheduleTest: SingleExecutorRunReport['summary']['windowScheduleTest'];
  if (cli.windowPages !== null) {
    const winExec = instantiateExecutor(executorKind, pageWasmBytes, tree, lineEngine);
    const winDriver = new WordWebPaginationDriver(winExec);
    const fg = winDriver.formatActiveWindow({ pageWindowCount: cli.windowPages });
    let idleSteps = 0;
    while (!winDriver.isLayoutClean && idleSteps < cli.maxPages) {
      const sl = winDriver.formatIdleSlice({ maxPagesInSlice: Math.max(1, cli.windowPages) });
      idleSteps += sl.formattedSteps;
      if (sl.formattedSteps === 0) break;
    }
    windowScheduleTest = {
      windowFormattedPages: fg.formattedSteps,
      idleCompletionSteps: idleSteps,
      finalPages: winDriver.pageCount,
      isClean: winDriver.isLayoutClean,
    };
    winExec.dispose();
  }

  const hitTestVerification = cli.verifyHitTest ? runHitTestVerification(lineEngine, pages) : undefined;
  const incrementalVerification = cli.testIncremental
    ? runIncrementalEquivalenceTest(
        executorKind,
        modelRawText,
        pageWasmBytes,
        lineWasmBytes,
        fontRegistry,
        cli.maxPages,
      )
    : undefined;

  finalExecutor?.dispose();

  return {
    executor: executorKind,
    summary: {
      medianPaginationUs,
      paginationSamplesUs,
      displayRenderUs: rendered.displayRenderUs,
      displayAndDrawUs: rendered.displayRenderUs,
      medianTotalRenderReadyUs: medianPaginationUs + rendered.displayRenderUs,
      totalColdWithDisplayUs: medianPaginationUs + rendered.displayRenderUs,
      pages: pages.length,
      totalLines: rendered.totalLines,
      bodyLines: rendered.totalBodyLines,
      footnoteLines: rendered.totalFootnoteLines,
      glyphRuns: rendered.totalGlyphRuns,
      glyphs: rendered.totalGlyphs,
      loadedFonts: lineEngine.loadedFontGuids.size,
      createParagraphCalls,
      formatLineCalls,
      cachedLineHits,
      ...(windowScheduleTest ? { windowScheduleTest } : {}),
      ...(hitTestVerification ? { hitTestVerification } : {}),
      ...(incrementalVerification !== undefined ? { incrementalVerification } : {}),
    },
    pages: rendered.pagesReport,
    svgFiles: rendered.svgFiles,
  };
}

export function runCli(argv: readonly string[]): void {
  const cli = parseCliArgs(argv);
  const modelRawText = fs.readFileSync(cli.modelPath, 'utf8');
  const model = JSON.parse(modelRawText) as WordWebDocumentModel;

  const lineWasmBytes = loadVerifiedWasmAsset(cli.assetsDir, 'line-core.wasm');
  const needsWlad =
    cli.executor === 'wlad' ||
    cli.executor === 'both' ||
    (cli.executor === 'auto' && !shouldAutoSelectJsExecutor(model));
  const pageWasmBytes = needsWlad ? loadVerifiedWasmAsset(cli.assetsDir, 'page-core.wasm') : null;

  const bundledFixtureDir = path.resolve(import.meta.dirname, '..', 'fixture');
  const offlineFixtureDir = fs.existsSync(bundledFixtureDir)
    ? bundledFixtureDir
    : path.resolve(cli.assetsDir, '../fixture');
  const fontRegistry = buildFontRegistry({
    fontsDir: cli.fontsDir,
    fallbackFontPath: cli.fallbackFont,
    offlineFixtureDir,
    embeddedFonts: model.embeddedFonts,
  });

  if (cli.executor === 'both') {
    const wladSvgDir = cli.svgDir ? path.join(cli.svgDir, 'wlad') : null;
    const jsSvgDir = cli.svgDir ? path.join(cli.svgDir, 'js') : null;

    const wladReport = runBenchmarkForExecutor({
      executorKind: 'wlad',
      cli,
      model,
      modelRawText,
      lineWasmBytes,
      pageWasmBytes,
      fontRegistry,
      svgDir: wladSvgDir,
    });
    const jsReport = runBenchmarkForExecutor({
      executorKind: 'js',
      cli,
      model,
      modelRawText,
      lineWasmBytes,
      pageWasmBytes: null,
      fontRegistry,
      svgDir: jsSvgDir,
    });

    const combined = {
      schema: 'word-web-offline-result/2',
      executor: 'both',
      sourcePath: model.meta?.sourcePath ?? cli.modelPath,
      comparison: {
        wladPages: wladReport.summary.pages,
        jsPages: jsReport.summary.pages,
        pageDiff: jsReport.summary.pages - wladReport.summary.pages,
        wladBodyLines: wladReport.summary.bodyLines,
        jsBodyLines: jsReport.summary.bodyLines,
        wladPaginationUs: wladReport.summary.medianPaginationUs,
        jsPaginationUs: jsReport.summary.medianPaginationUs,
      },
      // 顶层保留 summary/pages 字段以便 compare_docx.py 等单表脚本无缝读取主结果（优先取功能全集 jsReport）
      summary: jsReport.summary,
      pages: jsReport.pages,
      svgFiles: [...wladReport.svgFiles, ...jsReport.svgFiles],
      wlad: wladReport,
      js: jsReport,
    };

    if (cli.outJsonPath) {
      fs.mkdirSync(path.dirname(path.resolve(cli.outJsonPath)), { recursive: true });
      fs.writeFileSync(cli.outJsonPath, JSON.stringify(combined, null, 2));
    }
    console.log(
      JSON.stringify({
        sourcePath: combined.sourcePath,
        executor: 'both',
        comparison: combined.comparison,
        wladSummary: wladReport.summary,
        jsSummary: jsReport.summary,
        svgCount: combined.svgFiles.length,
      }),
    );
    return;
  }

  const chosenKind: 'wlad' | 'js' =
    cli.executor === 'auto' ? (shouldAutoSelectJsExecutor(model) ? 'js' : 'wlad') : cli.executor;

  const single = runBenchmarkForExecutor({
    executorKind: chosenKind,
    cli,
    model,
    modelRawText,
    lineWasmBytes,
    pageWasmBytes,
    fontRegistry,
    svgDir: cli.svgDir,
  });

  const report = {
    schema: 'word-web-offline-result/2',
    executor: chosenKind,
    sourcePath: model.meta?.sourcePath ?? cli.modelPath,
    summary: single.summary,
    pages: single.pages,
    svgFiles: single.svgFiles,
  };

  if (cli.outJsonPath) {
    fs.mkdirSync(path.dirname(path.resolve(cli.outJsonPath)), { recursive: true });
    fs.writeFileSync(cli.outJsonPath, JSON.stringify(report, null, 2));
  }
  console.log(
    JSON.stringify({
      sourcePath: report.sourcePath,
      executor: chosenKind,
      summary: report.summary,
      svgCount: report.svgFiles.length,
    }),
  );
}

if (import.meta.url === `file://${process.argv[1]}`) {
  runCli(process.argv.slice(2));
}
