/**
 * Word Web 行引擎（`line-core.wasm`）的强类型 TypeScript 封装。
 *
 * 完整还原 `main.js` 中的：
 * - `Pdd / Odd / Ndd` 段落与字符属性二进制序列化（含动态 `PAGE`/`NUMPAGES`/脚注编号替换）；
 * - `Qdd` 单行断行测量（`formatLine`）与单矩形浮动图文避让会话（`Ped / ASb / PBs`）；
 * - `DisplayLine` 构建、`Sdd` 选区高亮序列化、`IEi` 渲染回调收集及 `createPath` (`Xzb`) 三次贝塞尔字形轮廓提取；
 * - `queryLinePoint / queryLineCp / queryLineCpRange` (`Zdd` 24B TextCell) 与 `S7b / Z$i / T7b` 点选命中及光标几何反查。
 */

import assert from 'node:assert/strict';
import { WASI } from 'node:wasi';
import { BinaryReader, BinaryWriter } from './binary-codec.ts';
import { encodeFontCatalog, type FontRegistry } from './font-manager.ts';
import {
  formatWordCounter,
  GLYPH_PATH_EM_PX,
  LINE_UNITS_PER_INCH,
  UNITS_PER_PX,
  type PageDynamicFieldContext,
  type ParagraphLineProps,
  type ParagraphNode,
  type ParagraphRunSpec,
  type PlacedLine,
  type PlacedParagraphBox,
  type RunStyleSpec,
} from './model-schema.ts';

interface LineCoreWasmExports extends WebAssembly.Exports {
  getSerializerVersion(): number;
  init(): void;
  getSerializationBuffer(byteLength: number): number;
  createDynamicBuffer(byteLength: number): number;
  setDefaultFontId(serialPtr: number): void;
  fontCatalogDownloaded(dynPtr: number): void;
  fontDownloadCompleted(serialPtr: number): void;
  fontDownloadFailed(serialPtr: number): void;
  createLineLayoutContext(unitsPerInch: number): number;
  destroyLineLayoutContext?(ctx: number): void;
  createParagraph(ctx: number, serialPtr: number): number;
  destroyParagraph(ctx: number, paraHandle: number): void;
  formatLine(ctx: number, paraHandle: number, cp: number, colOptionsPtr: number): number;
  createDisplayLine(
    ctx: number,
    paraHandle: number,
    startCp: number,
    endCp: number,
    colOptionsPtr: number,
    isParagraphEnd: number,
  ): number;
  destroyDisplayLine(ctx: number, displayLineHandle: number): void;
  renderLine(
    ctx: number,
    displayLineHandle: number,
    rendererId: number,
    originXUnits: number,
    baselineYUnits: number,
    highlightsPtr: number,
  ): void;
  createPath(glyphId: number, emPx: number, rasterArg: number): number;
  queryLinePoint(ctx: number, displayLineHandle: number, localXUnits: number, baselineRelYUnits: number): number;
  queryLineCp(ctx: number, displayLineHandle: number, cp: number): number;
  queryLineCpRange(ctx: number, displayLineHandle: number, cpStart: number, cpLim: number): number;
}

export interface HighlightSpanSpec {
  /** 0 = 选区(#C6C6C6), 1 = 拼写红波浪线(#FF0000), 2 = 活跃批注(#DB3EB1), 3 = 非活跃批注, 4 = 悬停批注 */
  kind: number;
  cpStart: number;
  cpLim: number;
}

export type LinePaintCommand =
  | {
      kind: 'glyphRun';
      renderer: number;
      originXUnits: number;
      originYUnits: number;
      fontSizeUnits: number;
      colorArgb: number;
      fontFaceKey: number;
      rasterArg: number;
      glyphIds: number[];
      advancesUnits: number[];
      clusterCount: number;
    }
  | {
      kind: 'highlight';
      leftUnits: number;
      rightUnits: number;
      topUnits: number;
      bottomUnits: number;
      baseYUnits: number;
      highlightKind: number;
      isBackground: boolean;
      isStartEdge: boolean;
      isEndEdge: boolean;
    }
  | {
      kind: 'underline';
      style: number;
      xUnits: number;
      yUnits: number;
      offsetUnits: number;
      widthUnits: number;
      thicknessUnits: number;
      colorArgb: number;
    }
  | {
      kind: 'strikethrough';
      xUnits: number;
      yUnits: number;
      widthUnits: number;
      thicknessUnits: number;
      colorArgb: number;
    }
  | {
      kind: 'image';
      imageId: number;
      xUnits: number;
      yUnits: number;
      widthUnits: number;
      heightUnits: number;
    };

export interface MeasuredLineMetrics {
  startCp: number;
  endCp: number;
  ascentPx: number;
  descentPx: number;
  lineHeightPx: number;
  trailingTrimPx: number;
  isParaEnd: boolean;
  noFitWithCutout: boolean;
  isManualBreak: boolean;
  manualBreakKind: number;
  leftCutPx: number;
  rightCutPx: number;
}

export interface FloatCutoutRectPx {
  widthPx: number;
  heightPx: number;
  alignRight: boolean;
}

export interface ParagraphMeasureSession {
  readonly isReadyForMeasure: boolean;
  readonly effectiveTotalCpCount: number;
  formatLine(cp: number): { origin: { u: number; v: number }; metrics: MeasuredLineMetrics };
}

export interface LineTextCellPx {
  cpStart: number;
  cpLim: number;
  leftPx: number;
  widthPx: number;
  topRelBaselinePx: number;
  bottomRelBaselinePx: number;
}

export interface ParagraphHitTestResult {
  cp: number;
  snappedCp: number;
  lineIndex: number;
  cellBoundsInParaPx: { x: number; y: number; width: number; height: number };
}

export function encodeRunStyle(w: BinaryWriter, s: RunStyleSpec): void {
  w.utf16(s.fontFamily || 'Calibri');
  w.u32(s.fontSizeHalfPt >>> 0);
  w.bool(Boolean(s.bold));
  w.bool(Boolean(s.italic));
  w.bool(Boolean(s.kerning));
  w.bool(Boolean(s.underline));
  w.bool(Boolean(s.strikethrough));
  w.u32(s.colorArgb >>> 0);
  w.u8(s.verticalAlign & 0xff);
  w.bool(Boolean(s.isPageBreak));
  w.bool(Boolean(s.allCaps));
  w.bool(Boolean(s.smallCaps));
}

export function encodeRun(w: BinaryWriter, run: ParagraphRunSpec): void {
  w.u8(run.kind);
  if (run.kind === 0) {
    w.utf16(run.text);
    encodeRunStyle(w, run.style);
  } else if (run.kind === 1) {
    w.u32(run.imageId >>> 0);
    w.i32(run.widthEmu | 0);
    w.i32(run.heightEmu | 0);
    encodeRunStyle(w, run.style);
  } else {
    throw new Error(`未知的 ParagraphRunSpec kind: ${(run as { kind: number }).kind}`);
  }
}

/**
 * 将 `ParagraphNode`（结合当前页动态域上下文）构建为实际送入 `line-core.wasm` 的 `ParagraphLineProps` 与总 CP 长度。
 */
export function resolveDynamicParagraphLineProps(
  para: ParagraphNode,
  fieldCtx?: PageDynamicFieldContext,
): { lineProps: ParagraphLineProps; totalCpCount: number; variantKey: string } {
  const fields = para.readerProps.fields;
  if (!fieldCtx || !fields || fields.length === 0) {
    return {
      lineProps: para.lineProps,
      totalCpCount: para.readerProps.totalCpCount,
      variantKey: `${para.id}#r${para.revision ?? 0}`,
    };
  }

  let anySubstituted = false;
  const clonedRuns: ParagraphRunSpec[] = para.lineProps.runs.map((r) => (r.kind === 0 ? { ...r } : r));
  const variantParts: string[] = [`${para.id}#r${para.revision ?? 0}`];

  for (const field of fields) {
    const rIdx = field.runIndex;
    if (rIdx === undefined || rIdx < 0 || rIdx >= clonedRuns.length) continue;
    const targetRun = clonedRuns[rIdx];
    if (targetRun.kind !== 0) continue;

    let replacement: string | null = null;
    if (field.type === 0) {
      replacement = formatWordCounter(fieldCtx.pageNumber, fieldCtx.pageNumberFormat);
      variantParts.push(`p=${replacement}`);
    } else if (field.type === 1) {
      replacement = `${Math.max(1, fieldCtx.totalPages)}`;
      variantParts.push(`n=${replacement}`);
    } else if (field.type === 2 && field.footnoteId !== undefined && !field.customMark) {
      const mark = fieldCtx.footnoteMarks?.get(field.footnoteId);
      if (mark) {
        replacement = mark;
        variantParts.push(`fl${field.footnoteId}=${mark}`);
      }
    } else if (field.type === 3 && fieldCtx.activeFootnoteMark) {
      replacement = fieldCtx.activeFootnoteMark;
      variantParts.push(`fm=${replacement}`);
    }

    if (replacement !== null) {
      const hasTrailingEop = targetRun.text.endsWith('\r');
      const nextText = hasTrailingEop ? `${replacement}\r` : replacement;
      if (nextText !== targetRun.text) {
        clonedRuns[rIdx] = { kind: 0, text: nextText, style: targetRun.style };
        anySubstituted = true;
      }
    }
  }

  if (!anySubstituted) {
    return {
      lineProps: para.lineProps,
      totalCpCount: para.readerProps.totalCpCount,
      variantKey: `${para.id}#r${para.revision ?? 0}`,
    };
  }

  let totalCp = 0;
  for (const r of clonedRuns) {
    totalCp += r.kind === 0 ? r.text.length : 1;
  }
  return {
    lineProps: {
      ...para.lineProps,
      runs: clonedRuns,
    },
    totalCpCount: totalCp,
    variantKey: variantParts.join('|'),
  };
}

export function encodeParagraphForLineWasm(lineProps: ParagraphLineProps): Uint8Array {
  const w = new BinaryWriter(1024);
  w.i32(lineProps.indentLeftTwips | 0);
  w.i32(lineProps.indentRightTwips | 0);
  w.u8(lineProps.specialIndentType & 0xff);
  w.u32(lineProps.specialIndentTwips >>> 0);
  w.u8(lineProps.lineSpacingRule & 0xff);
  w.u32(lineProps.lineSpacingValue >>> 0);
  w.u8(lineProps.alignment & 0xff);
  w.bool(Boolean(lineProps.isListParagraph));
  w.bool(Boolean(lineProps.isRtl));
  w.u8(lineProps.listAlignment & 0xff);

  const tabs = lineProps.tabs ?? [];
  w.u32(tabs.length);
  for (const tab of tabs) {
    w.i32(tab.positionTwips | 0);
    w.u8(tab.alignment & 0xff);
    w.u8(tab.leader & 0xff);
  }
  w.u16(46); // '.'
  w.u16(44); // ','
  w.u32((lineProps.defaultTabTwips ?? 720) >>> 0);

  const runs = lineProps.runs ?? [];
  w.u32(runs.length);
  for (const r of runs) encodeRun(w, r);

  const prefixRuns = lineProps.prefixRuns ?? [];
  w.u32(prefixRuns.length);
  for (const r of prefixRuns) encodeRun(w, r);

  return w.bytes();
}

export function encodeHighlights(highlights: readonly HighlightSpanSpec[]): Uint8Array {
  if (highlights.length === 0) {
    return new Uint8Array([0, 0, 0, 0]);
  }
  const w = new BinaryWriter(4 + highlights.length * 9);
  w.u32(highlights.length);
  for (const h of highlights) {
    w.u8(h.kind & 0xff);
    w.u32(h.cpStart >>> 0);
    w.u32(h.cpLim >>> 0);
  }
  return w.bytes();
}

function fmtPathNum(v: number): string {
  return Number(v.toFixed(3)).toString();
}

export class LineCoreEngine {
  readonly api: LineCoreWasmExports;
  readonly ctx: number;
  readonly memory: WebAssembly.Memory;
  readonly fontRegistry: FontRegistry;
  readonly loadedFontGuids = new Set<string>();
  readonly diagnostics: string[] = [];

  private readonly pendingFontGuids = new Set<string>();
  private readonly paraHandles = new Map<string, number>();
  private readonly paraKeysByNodeId = new Map<number, Set<string>>();
  private readonly lineMeasureCache = new Map<string, Map<number, MeasuredLineMetrics>>();
  private readonly glyphSvgPathCache = new Map<string, string>();
  private activePaintCollector: LinePaintCommand[] | null = null;
  private readonly cacheLinesEnabled: boolean;

  createParagraphCalls = 0;
  formatLineCalls = 0;
  cachedLineHits = 0;

  constructor(
    lineWasmBytes: Uint8Array,
    fontRegistry: FontRegistry,
    usedFontFamilies: readonly string[] = [],
    cacheLinesEnabled = true,
  ) {
    this.fontRegistry = fontRegistry;
    this.cacheLinesEnabled = cacheLinesEnabled;

    const mod = new WebAssembly.Module(lineWasmBytes);
    const wasi = new WASI({ version: 'preview1', args: [], env: {}, preopens: {} });
    const memory = new WebAssembly.Memory({ initial: 512 });
    this.memory = memory;

    const host: WebAssembly.Imports = {
      env: { memory },
      wasi_snapshot_preview1: wasi.wasiImport as WebAssembly.ModuleImports,
      Experimentation: {
        getBooleanFeatureGate: (p: number, n: number, defaultValue: number): number => {
          const name = Buffer.from(memory.buffer, p, n).toString('utf8');
          switch (name) {
            case 'Microsoft.Office.WordOnline.LSPlus.InlineImages':
            case 'Microsoft.Office.WordOnline.LSPlus.LineBreaking':
            case 'Microsoft.Office.WordOnline.LSPlus.BasicLists':
            case 'Microsoft.Office.WordOnline.LSPlus.ListBulletSeeding':
            case 'Microsoft.Office.WordOnline.LSPlus.Capitalization':
              return 1;
            default:
              return defaultValue;
          }
        },
        isChangeGateEnabled: (): number => 1,
      },
      WasiFont: {
        // 注意：此处位于 C++ formatLine 栈内，只入队待加载 GUID，绝不在此处同步重入 getSerializationBuffer！
        download: (ptr: number): number => {
          const reader = new BinaryReader(memory.buffer, ptr);
          const guid = reader.utf16();
          this.pendingFontGuids.add(guid);
          return 0;
        },
        getLocal: (): number => 0,
        downloadInvalidationCallback: (): number => 0,
      },
      Log: {
        trace: (p: number): void => {
          const dv = new DataView(memory.buffer);
          const n = dv.getUint32(p + 5, true);
          this.diagnostics.push(Buffer.from(memory.buffer, p + 9, n * 2).toString('utf16le'));
        },
        failFast: (tag: number): never => {
          throw new Error(`LineServices failFast tag=${tag}: ${this.diagnostics.slice(-5).join(' | ')}`);
        },
      },
      Rendering: {
        drawGlyphRun: (
          renderer: number,
          originX: number,
          originY: number,
          fontSize: number,
          color: number,
          ptr: number,
          fontFaceKey: number,
          rasterArg: number,
        ): void => {
          if (!this.activePaintCollector) return;
          const r = new BinaryReader(memory.buffer, ptr);
          const nGlyphs = r.u32();
          const glyphIds: number[] = [];
          for (let i = 0; i < nGlyphs; i++) glyphIds.push(r.u16());
          const nAdv = r.u32();
          const advancesUnits: number[] = [];
          for (let i = 0; i < nAdv; i++) advancesUnits.push(r.f32());
          const clusterCount = r.i32();
          this.activePaintCollector.push({
            kind: 'glyphRun',
            renderer,
            originXUnits: originX,
            originYUnits: originY,
            fontSizeUnits: fontSize,
            colorArgb: color >>> 0,
            fontFaceKey,
            rasterArg,
            glyphIds,
            advancesUnits,
            clusterCount,
          });
        },
        drawHighlight: (
          _renderer: number,
          left: number,
          right: number,
          top: number,
          bottom: number,
          baseY: number,
          highlightKind: number,
          isBackground: number,
          startEdge: number,
          endEdge: number,
        ): void => {
          if (!this.activePaintCollector) return;
          this.activePaintCollector.push({
            kind: 'highlight',
            leftUnits: left,
            rightUnits: right,
            topUnits: top,
            bottomUnits: bottom,
            baseYUnits: baseY,
            highlightKind,
            isBackground: isBackground !== 0,
            isStartEdge: startEdge !== 0,
            isEndEdge: endEdge !== 0,
          });
        },
        drawUnderline: (
          _renderer: number,
          style: number,
          x: number,
          y: number,
          offset: number,
          width: number,
          thickness: number,
          color: number,
        ): void => {
          if (!this.activePaintCollector) return;
          this.activePaintCollector.push({
            kind: 'underline',
            style,
            xUnits: x,
            yUnits: y,
            offsetUnits: offset,
            widthUnits: width,
            thicknessUnits: thickness,
            colorArgb: color >>> 0,
          });
        },
        drawStrikethrough: (
          _renderer: number,
          x: number,
          y: number,
          width: number,
          thickness: number,
          _unused: number,
          color: number,
        ): void => {
          if (!this.activePaintCollector) return;
          this.activePaintCollector.push({
            kind: 'strikethrough',
            xUnits: x,
            yUnits: y,
            widthUnits: width,
            thicknessUnits: thickness,
            colorArgb: color >>> 0,
          });
        },
        drawImage: (_renderer: number, imageId: number, x: number, y: number, width: number, height: number): void => {
          if (!this.activePaintCollector) return;
          this.activePaintCollector.push({
            kind: 'image',
            imageId,
            xUnits: x,
            yUnits: y,
            widthUnits: width,
            heightUnits: height,
          });
        },
      },
    };

    const instance = new WebAssembly.Instance(mod, host);
    wasi.initialize(instance);
    this.api = instance.exports as LineCoreWasmExports;
    assert.equal(this.api.getSerializerVersion() >>> 0, 0x485099fc, 'line-core.wasm Serializer ABI 不匹配');
    this.api.init();

    // 1. 注入默认兜底字体
    this.supplyFontByGuid(fontRegistry.defaultGuid, false);
    const defIdWriter = new BinaryWriter(128);
    defIdWriter.utf16(fontRegistry.defaultGuid);
    this.api.setDefaultFontId(this.sendSerial(defIdWriter.bytes()));

    // 2. 注入完整多语言字体目录 MIc
    const catalogBytes = encodeFontCatalog(fontRegistry.catalogEntries);
    this.api.fontCatalogDownloaded(this.writeDynamic(catalogBytes));

    // 3. 预加载文档声明使用的全部字体及内嵌字体，杜绝排版热循环中缺字中断
    const wanted = new Set(usedFontFamilies.map((f) => String(f).toLowerCase()));
    for (const entry of fontRegistry.catalogEntries) {
      const isEmbedded = entry.faces.some((f) => f.guid.startsWith('embedded-'));
      if (isEmbedded || wanted.has(entry.familyName.toLowerCase())) {
        for (const face of entry.faces) {
          this.supplyFontByGuid(face.guid, false);
        }
      }
    }

    this.ctx = this.api.createLineLayoutContext(LINE_UNITS_PER_INCH);
  }

  sendSerial(bytes: Uint8Array): number {
    const ptr = this.api.getSerializationBuffer(bytes.byteLength);
    new Uint8Array(this.memory.buffer, ptr, bytes.byteLength).set(bytes);
    return ptr;
  }

  private writeDynamic(bytes: Uint8Array): number {
    const ptr = this.api.createDynamicBuffer(bytes.byteLength);
    new Uint8Array(this.memory.buffer, ptr, bytes.byteLength).set(bytes);
    return ptr;
  }

  private supplyFontByGuid(guid: string, fromRequest: boolean): void {
    if (this.loadedFontGuids.has(guid)) return;
    const fontBytes = this.fontRegistry.loadFontBytes(guid);
    if (!fontBytes || fontBytes.byteLength === 0) {
      const failWriter = new BinaryWriter(128);
      failWriter.utf16(guid);
      this.api.fontDownloadFailed(this.sendSerial(failWriter.bytes()));
      return;
    }
    this.loadedFontGuids.add(guid);
    const dynPtr = this.writeDynamic(fontBytes);
    const w = new BinaryWriter(128);
    w.utf16(guid);
    w.u32(dynPtr);
    w.u32(fontBytes.byteLength);
    w.bool(fromRequest);
    this.api.fontDownloadCompleted(this.sendSerial(w.bytes()));
  }

  flushPendingFonts(): boolean {
    if (this.pendingFontGuids.size === 0) return false;
    const guids = [...this.pendingFontGuids];
    this.pendingFontGuids.clear();
    for (const g of guids) this.supplyFontByGuid(g, true);
    return true;
  }

  packColumnOptions(widthUnits: number, leftReserveUnits = 0, rightReserveUnits = 0): Uint8Array {
    const w = new BinaryWriter(16);
    w.i32(widthUnits | 0);
    w.i32(leftReserveUnits | 0);
    w.i32(rightReserveUnits | 0);
    return w.bytes();
  }

  getOrCreateParagraphHandle(para: ParagraphNode, fieldCtx?: PageDynamicFieldContext): {
    handle: number;
    totalCpCount: number;
    variantKey: string;
  } {
    const resolved = resolveDynamicParagraphLineProps(para, fieldCtx);
    let handle = this.paraHandles.get(resolved.variantKey);
    if (handle === undefined) {
      const encoded = encodeParagraphForLineWasm(resolved.lineProps);
      handle = this.api.createParagraph(this.ctx, this.sendSerial(encoded));
      this.paraHandles.set(resolved.variantKey, handle);
      let keySet = this.paraKeysByNodeId.get(para.id);
      if (!keySet) {
        keySet = new Set();
        this.paraKeysByNodeId.set(para.id, keySet);
      }
      keySet.add(resolved.variantKey);
      this.createParagraphCalls++;
    }
    return {
      handle,
      totalCpCount: resolved.totalCpCount,
      variantKey: resolved.variantKey,
    };
  }

  /** 当某段落发生文本或属性编辑时，精确销毁其 Wasm 段落句柄与该段落的断行度量缓存。 */
  invalidateParagraph(paraId: number): void {
    const keys = this.paraKeysByNodeId.get(paraId);
    if (!keys) return;
    for (const variantKey of keys) {
      const handle = this.paraHandles.get(variantKey);
      if (handle !== undefined) {
        this.api.destroyParagraph(this.ctx, handle);
        this.paraHandles.delete(variantKey);
      }
      for (const cacheKey of [...this.lineMeasureCache.keys()]) {
        if (cacheKey.startsWith(`${variantKey}@`)) {
          this.lineMeasureCache.delete(cacheKey);
        }
      }
    }
    this.paraKeysByNodeId.delete(paraId);
  }

  resetStatsAndParagraphHandles(): void {
    for (const handle of this.paraHandles.values()) {
      this.api.destroyParagraph(this.ctx, handle);
    }
    this.paraHandles.clear();
    this.paraKeysByNodeId.clear();
    this.lineMeasureCache.clear();
    this.createParagraphCalls = 0;
    this.formatLineCalls = 0;
    this.cachedLineHits = 0;
  }

  formatSingleLine(
    para: ParagraphNode,
    cp: number,
    columnWidthPx: number,
    leftCutPx = 0,
    rightCutPx = 0,
    fieldCtx?: PageDynamicFieldContext,
  ): MeasuredLineMetrics {
    const { handle, variantKey } = this.getOrCreateParagraphHandle(para, fieldCtx);
    const widthUnits = Math.max(UNITS_PER_PX, Math.round(columnWidthPx * UNITS_PER_PX));
    const leftUnits = Math.max(0, Math.round(leftCutPx * UNITS_PER_PX));
    const rightUnits = Math.max(0, Math.round(rightCutPx * UNITS_PER_PX));

    const cacheKey = `${variantKey}@${widthUnits}:${leftUnits}:${rightUnits}`;
    let perCpCache = this.cacheLinesEnabled ? this.lineMeasureCache.get(cacheKey) : undefined;
    if (perCpCache) {
      const hit = perCpCache.get(cp);
      if (hit) {
        this.cachedLineHits++;
        return hit;
      }
    } else if (this.cacheLinesEnabled) {
      perCpCache = new Map();
      this.lineMeasureCache.set(cacheKey, perCpCache);
    }

    const colBytes = this.packColumnOptions(widthUnits, leftUnits, rightUnits);
    let ptr = this.api.formatLine(this.ctx, handle, cp >>> 0, this.sendSerial(colBytes));
    this.formatLineCalls++;
    if (this.flushPendingFonts()) {
      ptr = this.api.formatLine(this.ctx, handle, cp >>> 0, this.sendSerial(colBytes));
      this.formatLineCalls++;
    }

    const dv = new DataView(this.memory.buffer);
    const startCp = dv.getUint32(ptr, true);
    const endCp = dv.getUint32(ptr + 4, true);
    const ascentPx = dv.getInt32(ptr + 24, true) / UNITS_PER_PX;
    const descentPx = dv.getInt32(ptr + 28, true) / UNITS_PER_PX;
    const trailingTrimPx = dv.getInt32(ptr + 32, true) / UNITS_PER_PX;
    const isParaEnd = dv.getUint8(ptr + 40) !== 0;
    const noFitWithCutout = dv.getUint8(ptr + 41) !== 0;
    const isManualBreak = dv.getUint8(ptr + 42) !== 0;
    const manualBreakKind = dv.getUint8(ptr + 43);

    assert.equal(startCp, cp, `formatLine 起始 CP 不一致: 请求 ${cp}, 返回 ${startCp}`);
    assert.ok(endCp > startCp || noFitWithCutout, `formatLine 未推进 CP (para=${para.id}, cp=${cp})`);

    const metrics: MeasuredLineMetrics = {
      startCp,
      endCp,
      ascentPx,
      descentPx,
      lineHeightPx: ascentPx + descentPx,
      trailingTrimPx,
      isParaEnd,
      noFitWithCutout,
      isManualBreak,
      manualBreakKind,
      leftCutPx,
      rightCutPx,
    };
    perCpCache?.set(cp, metrics);
    return metrics;
  }

  /**
   * 创建段落断行测量会话（还原 `main.js` `Ped` / `ASb`：支持单矩形浮动图片避让与 `PBs` 窄槽跳过重试）。
   */
  createParagraphMeasureSession(
    para: ParagraphNode,
    columnWidthPx: number,
    cutout?: FloatCutoutRectPx | null,
    fieldCtx?: PageDynamicFieldContext,
  ): ParagraphMeasureSession {
    const { totalCpCount } = this.getOrCreateParagraphHandle(para, fieldCtx);
    let currentYPx = 0;

    const computeCutoutsAtY = (y: number): { leftPx: number; rightPx: number } => {
      if (!cutout || y >= cutout.heightPx) {
        return { leftPx: 0, rightPx: 0 };
      }
      if (cutout.widthPx >= columnWidthPx) {
        return { leftPx: columnWidthPx, rightPx: 0 };
      }
      return cutout.alignRight
        ? { leftPx: 0, rightPx: Math.max(0, cutout.widthPx) }
        : { leftPx: Math.max(0, cutout.widthPx), rightPx: 0 };
    };

    return {
      isReadyForMeasure: true,
      effectiveTotalCpCount: totalCpCount,
      formatLine: (cp: number) => {
        const cuts = computeCutoutsAtY(currentYPx);
        let metrics = this.formatSingleLine(para, cp, columnWidthPx, cuts.leftPx, cuts.rightPx, fieldCtx);
        // 对应 main.js Ped.formatLine: ma.PBs && (Na > 0 || l > 0) -> 跳跃至切口底部并以 (0, 0) 全宽重排该行
        if ((metrics.noFitWithCutout || metrics.endCp <= cp) && (cuts.leftPx > 0 || cuts.rightPx > 0) && cutout) {
          currentYPx = Math.max(currentYPx, cutout.heightPx);
          metrics = this.formatSingleLine(para, cp, columnWidthPx, 0, 0, fieldCtx);
        }
        const origin = { u: metrics.leftCutPx, v: currentYPx };
        currentYPx += metrics.lineHeightPx;
        return { origin, metrics };
      },
    };
  }

  /** 创建原生 `DisplayLine` 并在给定基线原点收集绘制回调。 */
  renderPlacedLine(
    para: ParagraphNode,
    line: PlacedLine,
    columnWidthPx: number,
    lineOriginXPx: number,
    baselineYPx: number,
    fieldCtx?: PageDynamicFieldContext,
    highlights: readonly HighlightSpanSpec[] = [],
  ): LinePaintCommand[] {
    const { handle } = this.getOrCreateParagraphHandle(para, fieldCtx);
    const colWidthUnits = Math.max(UNITS_PER_PX, Math.round(columnWidthPx * UNITS_PER_PX));
    const leftUnits = Math.max(0, Math.round(line.leftCutPx * UNITS_PER_PX));
    const rightUnits = Math.max(0, Math.round(line.rightCutPx * UNITS_PER_PX));
    const colOpts = this.packColumnOptions(colWidthUnits, leftUnits, rightUnits);

    let dl = this.api.createDisplayLine(
      this.ctx,
      handle,
      line.startCp >>> 0,
      line.endCp >>> 0,
      this.sendSerial(colOpts),
      line.isLastInPara ? 1 : 0,
    );
    if (this.flushPendingFonts()) {
      this.api.destroyDisplayLine(this.ctx, dl);
      dl = this.api.createDisplayLine(
        this.ctx,
        handle,
        line.startCp >>> 0,
        line.endCp >>> 0,
        this.sendSerial(colOpts),
        line.isLastInPara ? 1 : 0,
      );
    }

    const cmds: LinePaintCommand[] = [];
    this.activePaintCollector = cmds;
    try {
      const hlBytes = encodeHighlights(highlights);
      this.api.renderLine(
        this.ctx,
        dl,
        1,
        Math.round(lineOriginXPx * UNITS_PER_PX),
        Math.round(baselineYPx * UNITS_PER_PX),
        this.sendSerial(hlBytes),
      );
    } finally {
      this.activePaintCollector = null;
      this.api.destroyDisplayLine(this.ctx, dl);
    }
    return cmds;
  }

  /** 调用 `createPath(glyphId, 144, rasterArg)` 解码 `Xzb` 三次贝塞尔字形轮廓，按 `(fontFaceKey, glyphId)` 缓存。 */
  getGlyphSvgPath(fontFaceKey: number, rasterArg: number, glyphId: number): string {
    const cacheKey = `${fontFaceKey}:${glyphId}`;
    const cached = this.glyphSvgPathCache.get(cacheKey);
    if (cached !== undefined) return cached;

    let d = '';
    try {
      const ptr = this.api.createPath(glyphId, GLYPH_PATH_EM_PX, rasterArg);
      if (ptr) {
        const r = new BinaryReader(this.memory.buffer, ptr);
        const cmdCount = r.u32();
        const parts: string[] = [];
        for (let i = 0; i < cmdCount; i++) {
          const cmd = r.u8();
          const dataLen = r.u32();
          const nums: number[] = [];
          for (let k = 0; k < dataLen; k++) nums.push(r.f32());
          if (cmd === 0 && nums.length >= 2) {
            parts.push(`M${fmtPathNum(nums[0])} ${fmtPathNum(nums[1])}`);
          } else if (cmd === 1 && nums.length >= 2) {
            parts.push(`L${fmtPathNum(nums[0])} ${fmtPathNum(nums[1])}`);
          } else if (cmd === 2 && nums.length >= 6) {
            parts.push(
              `C${fmtPathNum(nums[0])} ${fmtPathNum(nums[1])} ${fmtPathNum(nums[2])} ${fmtPathNum(nums[3])} ${fmtPathNum(nums[4])} ${fmtPathNum(nums[5])}`,
            );
          } else if (cmd === 3) {
            parts.push('Z');
          }
        }
        d = parts.join('');
      }
    } catch {
      d = '';
    }
    this.glyphSvgPathCache.set(cacheKey, d);
    return d;
  }

  private readTextCellAt(ptr: number): LineTextCellPx {
    const dv = new DataView(this.memory.buffer);
    return {
      cpStart: dv.getUint32(ptr, true),
      cpLim: dv.getUint32(ptr + 4, true),
      leftPx: dv.getInt32(ptr + 8, true) / UNITS_PER_PX,
      widthPx: dv.getInt32(ptr + 12, true) / UNITS_PER_PX,
      topRelBaselinePx: dv.getInt32(ptr + 16, true) / UNITS_PER_PX,
      bottomRelBaselinePx: dv.getInt32(ptr + 20, true) / UNITS_PER_PX,
    };
  }

  private withDisplayLine<T>(
    paraBox: PlacedParagraphBox,
    line: PlacedLine,
    fn: (displayLineHandle: number) => T,
  ): T {
    const { handle } = this.getOrCreateParagraphHandle(paraBox.node, paraBox.fieldContext);
    const colWidthUnits = Math.max(UNITS_PER_PX, Math.round(paraBox.size.nf * UNITS_PER_PX));
    const leftUnits = Math.max(0, Math.round(line.leftCutPx * UNITS_PER_PX));
    const rightUnits = Math.max(0, Math.round(line.rightCutPx * UNITS_PER_PX));
    const colOpts = this.packColumnOptions(colWidthUnits, leftUnits, rightUnits);
    const dl = this.api.createDisplayLine(
      this.ctx,
      handle,
      line.startCp >>> 0,
      line.endCp >>> 0,
      this.sendSerial(colOpts),
      line.isLastInPara ? 1 : 0,
    );
    try {
      return fn(dl);
    } finally {
      this.api.destroyDisplayLine(this.ctx, dl);
    }
  }

  /**
   * 还原 `main.js` `S7b` + `Z$i`：将段落盒局部坐标 `(localXPx, localYPx)` 解析为命中的字符 CP 与半字宽停靠光标 CP。
   */
  hitTestParagraphPoint(paraBox: PlacedParagraphBox, localXPx: number, localYPx: number): ParagraphHitTestResult | null {
    const lines = paraBox.lines;
    if (lines.length === 0) return null;

    let lineIndex = lines.length - 1;
    for (let i = 0; i < lines.length; i++) {
      if (localYPx < lines[i].origin.v + lines[i].lineHeightPx) {
        lineIndex = i;
        break;
      }
    }
    const line = lines[lineIndex];
    const lineAnalysis = this.analyzeLineRuns(paraBox.node, line.startCp, line.endCp, paraBox.fieldContext);
    if (!lineAnalysis.hasRenderableContent) {
      return {
        cp: line.startCp,
        snappedCp: line.startCp,
        lineIndex,
        cellBoundsInParaPx: {
          x: line.origin.u,
          y: line.origin.v,
          width: 0,
          height: line.lineHeightPx,
        },
      };
    }

    const baselineYPx = line.origin.v + line.ascentPx;
    const relXPx = localXPx - line.origin.u;
    const relXUnits = Math.round(relXPx * UNITS_PER_PX);
    const relYUnits = Math.round((localYPx - baselineYPx) * UNITS_PER_PX);

    const cell = this.withDisplayLine(paraBox, line, (dl) => {
      // 行内对象原子（kind=1，如图片、图表、OLE 图标）无字形簇，优先用 queryLineCp 精确命中其外框，避免 queryLinePoint 簇数除零。
      for (const objCp of lineAnalysis.inlineObjectCps) {
        const objCell = this.readTextCellAt(this.api.queryLineCp(this.ctx, dl, objCp >>> 0));
        if (
          !lineAnalysis.hasShapedText ||
          (relXPx >= objCell.leftPx - 0.5 && relXPx <= objCell.leftPx + objCell.widthPx + 0.5)
        ) {
          return objCell;
        }
      }
      try {
        const ptr = this.api.queryLinePoint(this.ctx, dl, relXUnits, relYUnits);
        return this.readTextCellAt(ptr);
      } catch {
        // 对仅含制表符或零宽格式符等无字形簇区间，退化为基于 queryLineCp 的精确线性扫描。
        return this.findCellByCpScan(dl, line.startCp, line.endCp, relXPx);
      }
    });

    const cellX = line.origin.u + cell.leftPx;
    const cellY = baselineYPx + cell.topRelBaselinePx;
    const cellW = cell.widthPx;
    const cellH = Math.max(0, cell.bottomRelBaselinePx - cell.topRelBaselinePx);

    // Z$i 半字宽与行尾停靠公式
    const atLineEnd = cell.cpStart >= line.endCp - 1;
    const snappedCp = localXPx <= cellX + cellW / 2 || atLineEnd ? cell.cpStart : cell.cpStart + 1;

    return {
      cp: cell.cpStart,
      snappedCp,
      lineIndex,
      cellBoundsInParaPx: { x: cellX, y: cellY, width: cellW, height: cellH },
    };
  }

  private findCellByCpScan(dl: number, startCp: number, endCp: number, relXPx: number): LineTextCellPx {
    let best = this.readTextCellAt(this.api.queryLineCp(this.ctx, dl, startCp >>> 0));
    let bestDist = Infinity;
    const limit = Math.max(startCp + 1, endCp);
    for (let cp = startCp; cp < limit; cp++) {
      const candidate = this.readTextCellAt(this.api.queryLineCp(this.ctx, dl, cp >>> 0));
      if (relXPx >= candidate.leftPx && relXPx <= candidate.leftPx + candidate.widthPx) {
        return candidate;
      }
      const center = candidate.leftPx + candidate.widthPx * 0.5;
      const dist = Math.abs(relXPx - center);
      if (dist < bestDist) {
        bestDist = dist;
        best = candidate;
      }
    }
    return best;
  }

  private analyzeLineRuns(
    para: ParagraphNode,
    startCp: number,
    endCp: number,
    fieldCtx?: PageDynamicFieldContext,
  ): {
    hasRenderableContent: boolean;
    hasShapedText: boolean;
    inlineObjectCps: number[];
  } {
    const resolved = resolveDynamicParagraphLineProps(para, fieldCtx);
    const inlineObjectCps: number[] = [];
    let hasShapedText = false;
    let cursor = 0;
    for (const r of resolved.lineProps.runs) {
      const len = r.kind === 0 ? r.text.length : 1;
      const runStart = cursor;
      const runEnd = cursor + len;
      cursor = runEnd;
      if (runEnd <= startCp || runStart >= endCp) continue;
      if (r.kind === 1) {
        inlineObjectCps.push(runStart);
      } else {
        const subStart = Math.max(0, startCp - runStart);
        const subEnd = Math.min(r.text.length, endCp - runStart);
        for (let i = subStart; i < subEnd; i++) {
          const ch = r.text.charCodeAt(i);
          if (ch !== 0x0d && ch !== 0x0c && ch !== 0x0e && ch !== 0x0b) {
            hasShapedText = true;
            break;
          }
        }
      }
    }
    return {
      hasRenderableContent: hasShapedText || inlineObjectCps.length > 0,
      hasShapedText,
      inlineObjectCps,
    };
  }

  /**
   * 还原 `main.js` `T7b`：反查指定 `cp` 在已排段落盒内的字符包围盒（相对段落盒左上角，单位 CSS px）。
   */
  queryParagraphCpBounds(
    paraBox: PlacedParagraphBox,
    cp: number,
  ): { lineIndex: number; boundsInParaPx: { x: number; y: number; width: number; height: number } } | null {
    for (let i = 0; i < paraBox.lines.length; i++) {
      const line = paraBox.lines[i];
      if (cp >= line.startCp && cp < line.endCp) {
        const cell = this.withDisplayLine(paraBox, line, (dl) => {
          const ptr = this.api.queryLineCp(this.ctx, dl, cp >>> 0);
          return this.readTextCellAt(ptr);
        });
        const baselineYPx = line.origin.v + line.ascentPx;
        return {
          lineIndex: i,
          boundsInParaPx: {
            x: line.origin.u + cell.leftPx,
            y: baselineYPx + cell.topRelBaselinePx,
            width: cell.widthPx,
            height: Math.max(0, cell.bottomRelBaselinePx - cell.topRelBaselinePx),
          },
        };
      }
    }
    return null;
  }
}
