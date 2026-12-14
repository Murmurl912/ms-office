/**
 * PowerPoint Web 原生 C++ 文字排版引擎 (`textlayout_opt.wasm` + `textlayout.data` + `textlayout.wordbreak.data`)
 * 纯 TypeScript 独立 WASI / MEMFS 宿主适配器与输出解码器。
 *
 * 严格遵循 `7dee9a5b` 实测验证的 ABI：
 * - Emscripten 6 切片 VFS (`/data/files/data/dwrite10/*.bin` + `/platformsdk/.../*.nls`) 与 96 字节 `struct stat`
 * - `GetLineBreaksProxy` (UTF-8 in / UTF-8 out + `DeleteCharArray`)
 * - `GetShapeBuilderTextDetailsProxy` (UTF-16LE in / UTF-16LE out + `DeleteCharArray`)
 * - `wasmJsonReviver` 保留 `clr`/`clrFg`/`clrBg` 八位 `RRGGBBAA` 色值并还原数值字段
 * - 完整解码 4096-EM `glyphStore` 贝塞尔轮廓、`l.c` 与紧凑 `l.s.v` 行字符、项目符号 (`blt`)、下划线/删除线 (`stkspr`)
 * - 支持 `normAutofit` 动态缩放与 `shapeCP <-> (paragraphIndex, paragraphCp)` 两级字符命中测试
 */

import crypto from 'node:crypto';
import fs from 'node:fs';
import { mapShapeCpToParagraph, projectShapeText, type ParagraphModel, type RunStyleModel, type TextBodyModel, type TextBoxStyleModel, type TextSpacingModel } from './model-schema.ts';
import type { FontResolutionConfig } from './font-manager.ts';
import { EMU_PER_PX, PX_PER_PT } from './shape-geometry.ts';

interface VfsPreloadEntry {
  readonly path: string;
  readonly start: number;
  readonly end: number;
}

const PRELOAD_FILES: readonly VfsPreloadEntry[] = [
  { path: '/data/files/data/dwrite10/Fallback.bin', start: 0, end: 18678 },
  { path: '/data/files/data/dwrite10/UcdData.bin', start: 18678, end: 182418 },
  { path: '/platformsdk/android/androidjava/platformsdk/plat/assets/c_1252.nls', start: 182418, end: 248500 },
  { path: '/platformsdk/android/androidjava/platformsdk/plat/assets/l_intl.nls', start: 248500, end: 258426 },
  { path: '/platformsdk/android/androidjava/platformsdk/plat/assets/locale.nls', start: 258426, end: 1067626 },
  { path: '/platformsdk/android/androidjava/platformsdk/plat/assets/sortdefault.nls', start: 1067626, end: 4036918 },
];

const VFS_DIRS: readonly string[] = [
  '/',
  '/tmp',
  '/home',
  '/home/web_user',
  '/dev',
  '/system',
  '/system/fonts',
  '/data',
  '/data/files',
  '/data/files/data',
  '/data/files/data/dwrite10',
  '/platformsdk',
  '/platformsdk/android',
  '/platformsdk/android/androidjava',
  '/platformsdk/android/androidjava/platformsdk',
  '/platformsdk/android/androidjava/platformsdk/plat',
  '/platformsdk/android/androidjava/platformsdk/plat/assets',
];

const ALMOST_COLOR_KEYS = new Set(['clr', 'clrFg', 'clrBg']);

function wasmJsonReviver(key: string, value: unknown): unknown {
  if (ALMOST_COLOR_KEYS.has(key)) return value;
  if (typeof value === 'string' && value.trim() !== '') {
    const n = Number(value);
    return Number.isNaN(n) ? value : n;
  }
  return value;
}

function normalizeVfsPath(rawPath: string): string {
  const parts: string[] = [];
  for (const seg of rawPath.split('/').filter(Boolean)) {
    if (seg === '.') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return '/' + parts.join('/');
}

function argbToRgbTriple(argb: number): [number, number, number] {
  return [(argb >>> 16) & 0xff, (argb >>> 8) & 0xff, argb & 0xff];
}

function argbAlphaRatio(argb: number): number {
  return ((argb >>> 24) & 0xff) / 255;
}

export function wasmHexRgbaToCss(hex: string | undefined, fallbackRgb = '#000000'): { color: string; opacity: number } {
  if (!hex || typeof hex !== 'string') return { color: fallbackRgb, opacity: 1 };
  const clean = hex.replace(/^#/, '').trim();
  if (clean.length === 8) {
    const r = clean.slice(0, 2);
    const g = clean.slice(2, 4);
    const b = clean.slice(4, 6);
    const a = parseInt(clean.slice(6, 8), 16) / 255;
    return { color: `#${r}${g}${b}`, opacity: Number.isFinite(a) ? a : 1 };
  }
  if (clean.length === 6) {
    return { color: `#${clean}`, opacity: 1 };
  }
  return { color: fallbackRgb, opacity: 1 };
}

function sanitizeUtf16RunText(text: string): string {
  // 清理孤立代理项，避免 C++ UTF-16 <-> UTF-8 转换抛出 surrogate 异常
  let dirty = false;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = i + 1 < text.length ? text.charCodeAt(i + 1) : 0;
      if (next >= 0xdc00 && next <= 0xdfff) {
        i++;
      } else {
        dirty = true;
        break;
      }
    } else if (code >= 0xdc00 && code <= 0xdfff) {
      dirty = true;
      break;
    }
  }
  if (!dirty) return text;
  let out = '';
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = i + 1 < text.length ? text.charCodeAt(i + 1) : 0;
      if (next >= 0xdc00 && next <= 0xdfff) {
        out += text[i] + text[i + 1];
        i++;
      } else {
        out += '\uFFFD';
      }
    } else if (code >= 0xdc00 && code <= 0xdfff) {
      out += '\uFFFD';
    } else {
      out += text[i];
    }
  }
  return out;
}

function mapAlignmentToEnum(algn: ParagraphModel['pPr']['alignment']): 0 | 1 | 2 | 3 | 4 | 5 | 6 {
  switch (algn) {
    case 'center':
      return 1;
    case 'right':
      return 2;
    case 'justify':
      return 3;
    case 'justifyLow':
      return 4;
    case 'distributed':
      return 5;
    case 'thaiDistributed':
      return 6;
    case 'left':
    default:
      return 0;
  }
}

function mapAnchorToEnum(anchor: TextBoxStyleModel['anchor']): 0 | 1 | 2 {
  switch (anchor) {
    case 'middle':
      return 1;
    case 'bottom':
      return 2;
    case 'top':
    default:
      return 0;
  }
}

function mapVertToEnum(dir: string): 0 | 1 | 2 | 3 | 4 | 5 | 6 {
  switch (dir) {
    case 'vertical':
      return 1;
    case 'vertical270':
      return 2;
    case 'stacked':
      return 3;
    case 'eastAsianVertical':
      return 4;
    case 'mongolianVertical':
      return 5;
    case 'stackedRightToLeft':
      return 6;
    case 'horizontal':
    default:
      return 0;
  }
}

function mapFontAlignToEnum(fa: ParagraphModel['pPr']['fontAlignment']): 0 | 1 | 2 | 3 | 4 {
  switch (fa) {
    case 'top':
      return 1;
    case 'center':
      return 2;
    case 'baseline':
      return 3;
    case 'bottom':
      return 4;
    case 'automatic':
    default:
      return 0;
  }
}

function mapTabAlignToEnum(algn: string): 0 | 1 | 2 | 3 {
  switch (algn) {
    case 'center':
      return 1;
    case 'right':
      return 2;
    case 'decimal':
      return 3;
    case 'left':
    default:
      return 0;
  }
}

function encodeSpacing(sp: TextSpacingModel | undefined): { itemField: { __type: 0 | 1; valField: number } } | undefined {
  if (!sp) return undefined;
  if (sp.kind === 'percent') {
    return { itemField: { __type: 0, valField: Math.max(1000, Math.round(sp.value100k)) } };
  }
  return { itemField: { __type: 1, valField: Math.max(0, Math.round(sp.centipts)) } };
}

export interface GlyphVectorEntry {
  fontInfo: string;
  glyphId: number;
  /** 将 `"M;x;y;L;...;E"` 解析后的归一化 4096-EM SVG 路径串（尚未缩放） */
  svgD: string;
}

export interface PlacedGlyphInstance {
  fontInfo: string;
  glyphId: number;
  /** 相对于行基线原点的偏移 (px) */
  offsetX: number;
  offsetY: number;
  /** 字体实际字号 (EMU)，转换成 4096-EM 的像素倍率为 sizeEmu / (9525 * 4096) */
  sizeEmu: number;
  color: string;
  opacity: number;
}

export interface PlacedCharBox {
  shapeCp: number;
  paragraphIndex: number;
  paragraphCp: number;
  /** 相对于行原点的字符边框 (px) */
  left: number;
  top: number;
  right: number;
  bottom: number;
  isWhitespace: boolean;
  glyphs: PlacedGlyphInstance[];
}

export interface PlacedTextStroke {
  kind: 'highlight' | 'underline' | 'strike';
  styleType: string;
  startX: number;
  endX: number;
  yOffsetPx: number;
  thicknessPx: number;
  color: string;
  opacity: number;
}

export interface PlacedTextLine {
  paragraphIndex: number;
  rangeStartInPara: number;
  rangeLengthInPara: number;
  shapeCpStart: number;
  baselineX: number;
  baselineY: number;
  bounds: { left: number; top: number; right: number; bottom: number };
  effectiveAscent: number;
  effectiveDescent: number;
  chars: PlacedCharBox[];
  strokes: PlacedTextStroke[];
}

export interface PlacedBullet {
  baselineX: number;
  baselineY: number;
  glyphs: PlacedGlyphInstance[];
}

export interface DecodedShapeTextLayout {
  responseCode: string;
  appliedFontScale: number;
  /** 文本框空间原点（相对于传入形状内容框 [0..frameW, 0..frameH] 的增量 px） */
  frameOriginX: number;
  frameOriginY: number;
  frameAngleDeg: number;
  framePivotX: number;
  framePivotY: number;
  clipRect?: { left?: number; top?: number; right?: number; bottom?: number };
  totalHeightPx: number;
  totalWidthPx: number;
  lines: PlacedTextLine[];
  bullets: PlacedBullet[];
  glyphStore: Map<string, GlyphVectorEntry>;
}

export interface TextHitTestResult {
  shapeCp: number;
  paragraphIndex: number;
  paragraphCp: number;
  lineIndex: number;
  isAnchoredToPrevious: boolean;
  charBoundsFramePx: { left: number; top: number; right: number; bottom: number };
}

interface RangeLookup<T> {
  start: number;
  end: number;
  value: T;
}

function findInRanges<T>(ranges: readonly RangeLookup<T>[], cp: number): T | undefined {
  for (const r of ranges) {
    if (cp >= r.start && cp < r.end) return r.value;
  }
  return ranges[ranges.length - 1]?.value;
}

function parseGlyphPtsToSvgD(pts: string): string {
  if (!pts) return '';
  const tokens = pts.split(';');
  const out: string[] = [];
  let i = 0;
  while (i < tokens.length) {
    const cmd = tokens[i++];
    if (cmd === 'M' && i + 1 < tokens.length) {
      out.push(`M${tokens[i++]} ${tokens[i++]}`);
    } else if (cmd === 'L' && i + 1 < tokens.length) {
      out.push(`L${tokens[i++]} ${tokens[i++]}`);
    } else if (cmd === 'Q' && i + 3 < tokens.length) {
      out.push(`Q${tokens[i++]} ${tokens[i++]} ${tokens[i++]} ${tokens[i++]}`);
    } else if (cmd === 'C' && i + 5 < tokens.length) {
      out.push(`C${tokens[i++]} ${tokens[i++]} ${tokens[i++]} ${tokens[i++]} ${tokens[i++]} ${tokens[i++]}`);
    } else if (cmd === 'E') {
      out.push('Z');
    } else {
      // 跳过未知参数直到下一个命令字母
      while (i < tokens.length && !/^[MLQCE]$/.test(tokens[i])) i++;
    }
  }
  return out.join(' ');
}

export class PptTextWasmEngine {
  readonly assetDir: string;
  readonly bootMs: number;
  readonly fontLoadMs: number;

  private readonly exp: Record<string, any>;
  private readonly memory: WebAssembly.Memory;
  private readonly utf8Dec = new TextDecoder('utf-8');
  private readonly utf8Enc = new TextEncoder();
  private readonly fontConfig: FontResolutionConfig;

  private constructor(
    assetDir: string,
    exp: Record<string, any>,
    fontConfig: FontResolutionConfig,
    bootMs: number,
    fontLoadMs: number,
  ) {
    this.assetDir = assetDir;
    this.exp = exp;
    this.memory = exp.memory;
    this.fontConfig = fontConfig;
    this.bootMs = bootMs;
    this.fontLoadMs = fontLoadMs;
  }

  static async create(options: {
    wasmDir: string;
    fontConfig: FontResolutionConfig;
    maxHeapBytes?: number;
  }): Promise<PptTextWasmEngine> {
    const t0 = performance.now();
    const wasmBytes = fs.readFileSync(`${options.wasmDir}/textlayout_opt.wasm`);
    const dataBytes = fs.readFileSync(`${options.wasmDir}/textlayout.data`);
    const wbBytes = fs.readFileSync(`${options.wasmDir}/textlayout.wordbreak.data`);

    const vfsFiles = new Map<string, Uint8Array>();
    const vfsDirs = new Set<string>(VFS_DIRS);
    for (const f of PRELOAD_FILES) {
      vfsFiles.set(f.path, dataBytes.subarray(f.start, f.end));
    }

    let memory!: WebAssembly.Memory;
    let exp!: Record<string, any>;
    const u8 = () => new Uint8Array(memory.buffer);
    const dv = () => new DataView(memory.buffer);
    const utf8Dec = new TextDecoder('utf-8');
    const utf8Enc = new TextEncoder();
    const maxHeap = options.maxHeapBytes ?? 512_000_000;

    const readUtf8 = (ptr: number): string => {
      if (!ptr) return '';
      const b = u8();
      let end = ptr;
      while (b[end]) end++;
      return utf8Dec.decode(b.subarray(ptr, end));
    };

    let nextFd = 3;
    const fds = new Map<number, { path: string; data?: Uint8Array; pos: number; isDir: boolean }>([
      [0, { path: '/dev/stdin', pos: 0, isDir: false }],
      [1, { path: '/dev/stdout', pos: 0, isDir: false }],
      [2, { path: '/dev/stderr', pos: 0, isDir: false }],
    ]);

    const resolveAt = (dirfd: number, pathPtr: number): string => {
      const raw = readUtf8(pathPtr);
      if (raw.startsWith('/')) return normalizeVfsPath(raw);
      const base = dirfd === -100 ? '/' : (fds.get(dirfd)?.path ?? '/');
      return normalizeVfsPath(`${base}/${raw}`);
    };

    const writeStat96 = (ptr: number, size: number, isDir: boolean, ino = 1): number => {
      const view = dv();
      for (let i = 0; i < 96; i += 4) view.setUint32(ptr + i, 0, true);
      view.setInt32(ptr + 0, 1, true);
      view.setInt32(ptr + 4, isDir ? 16895 : 33206, true);
      view.setUint32(ptr + 8, 1, true);
      view.setBigInt64(ptr + 24, BigInt(size), true);
      view.setInt32(ptr + 32, 4096, true);
      view.setInt32(ptr + 36, Math.ceil(size / 4096), true);
      view.setBigInt64(ptr + 88, BigInt(ino), true);
      return 0;
    };

    const envVars = [
      'USER=web_user',
      'LOGNAME=web_user',
      'PATH=/',
      'PWD=/',
      'HOME=/home/web_user',
      'LANG=C.UTF-8',
    ];

    const handlers: Record<string, (...args: number[]) => number | void> = {
      abort() {
        throw new WebAssembly.RuntimeError('textlayout_opt.wasm aborted');
      },
      LogTypedCallback() {},
      emscripten_get_now: () => performance.now(),
      emscripten_date_now: () => Date.now(),
      _emscripten_get_now_is_monotonic: () => 1,
      emscripten_get_heap_max: () => maxHeap,
      emscripten_resize_heap(requested: number) {
        const req = requested >>> 0;
        const old = memory.buffer.byteLength;
        if (req <= old || req > maxHeap) return 0;
        const target = Math.min(maxHeap, Math.ceil(Math.max(req, old * 1.2) / 65536) * 65536);
        memory.grow((target - old) / 65536);
        return 1;
      },
      getentropy(buf: number, len: number) {
        crypto.randomFillSync(u8(), buf, len);
        return 0;
      },
      environ_sizes_get(pcount: number, pbuf: number) {
        dv().setUint32(pcount, envVars.length, true);
        dv().setUint32(
          pbuf,
          envVars.reduce((sum, item) => sum + Buffer.byteLength(item) + 1, 0),
          true,
        );
        return 0;
      },
      environ_get(envPtr: number, bufPtr: number) {
        let p = bufPtr;
        for (let i = 0; i < envVars.length; i++) {
          dv().setUint32(envPtr + i * 4, p, true);
          const encoded = utf8Enc.encode(envVars[i]);
          u8().set(encoded, p);
          u8()[p + encoded.length] = 0;
          p += encoded.length + 1;
        }
        return 0;
      },
      __syscall_openat(dirfd: number, pathPtr: number) {
        const resolved = resolveAt(dirfd, pathPtr);
        if (vfsFiles.has(resolved)) {
          const fd = nextFd++;
          fds.set(fd, { path: resolved, data: vfsFiles.get(resolved), pos: 0, isDir: false });
          return fd;
        }
        if (vfsDirs.has(resolved)) {
          const fd = nextFd++;
          fds.set(fd, { path: resolved, pos: 0, isDir: true });
          return fd;
        }
        return -44;
      },
      __syscall_fstat64(fd: number, buf: number) {
        const entry = fds.get(fd);
        return entry ? writeStat96(buf, entry.isDir ? 4096 : (entry.data?.byteLength ?? 0), entry.isDir, fd) : -8;
      },
      __syscall_stat64(pathPtr: number, buf: number) {
        const resolved = resolveAt(-100, pathPtr);
        if (vfsFiles.has(resolved)) return writeStat96(buf, vfsFiles.get(resolved)!.byteLength, false);
        if (vfsDirs.has(resolved)) return writeStat96(buf, 4096, true);
        return -44;
      },
      __syscall_lstat64(pathPtr: number, buf: number) {
        return handlers.__syscall_stat64(pathPtr, buf);
      },
      __syscall_newfstatat(dirfd: number, pathPtr: number, buf: number) {
        const resolved = resolveAt(dirfd, pathPtr);
        if (vfsFiles.has(resolved)) return writeStat96(buf, vfsFiles.get(resolved)!.byteLength, false);
        if (vfsDirs.has(resolved)) return writeStat96(buf, 4096, true);
        return -44;
      },
      __syscall_getdents64: (fd: number) => (!fds.get(fd)?.isDir ? -8 : 0),
      __syscall_ioctl: () => -59,
      fd_read(fd: number, iov: number, iovcnt: number, pnum: number) {
        const entry = fds.get(fd);
        if (!entry?.data) return 8;
        let total = 0;
        for (let i = 0; i < iovcnt; i++) {
          const ptr = dv().getUint32(iov + i * 8, true);
          const len = dv().getUint32(iov + i * 8 + 4, true);
          const n = Math.min(len, entry.data.byteLength - entry.pos);
          if (n > 0) {
            u8().set(entry.data.subarray(entry.pos, entry.pos + n), ptr);
            entry.pos += n;
            total += n;
          }
          if (n < len) break;
        }
        dv().setUint32(pnum, total, true);
        return 0;
      },
      fd_seek(fd: number, lo: number, hi: number, whence: number, outPtr: number) {
        const entry = fds.get(fd);
        if (!entry?.data) return 8;
        const off = Number(BigInt.asIntN(64, (BigInt(hi >>> 0) << 32n) | BigInt(lo >>> 0)));
        const next = whence === 0 ? off : whence === 1 ? entry.pos + off : entry.data.byteLength + off;
        if (next < 0) return 28;
        entry.pos = next;
        dv().setBigInt64(outPtr, BigInt(next), true);
        return 0;
      },
      fd_write(_fd: number, iov: number, iovcnt: number, pnum: number) {
        let total = 0;
        for (let i = 0; i < iovcnt; i++) total += dv().getUint32(iov + i * 8 + 4, true);
        dv().setUint32(pnum, total, true);
        return 0;
      },
      fd_close(fd: number) {
        fds.delete(fd);
        return 0;
      },
      _mmap_js(
        len: number,
        _prot: number,
        _flags: number,
        fd: number,
        lo: number,
        hi: number,
        allocPtr: number,
        addrPtr: number,
      ) {
        const entry = fds.get(fd);
        if (!entry?.data) return -8;
        const off = Number((BigInt(hi >>> 0) << 32n) | BigInt(lo >>> 0));
        const aligned = Math.ceil(len / 65536) * 65536;
        const ptr = exp.emscripten_builtin_memalign(65536, aligned);
        if (!ptr) return -48;
        u8().fill(0, ptr, ptr + aligned);
        u8().set(entry.data.subarray(off, Math.min(entry.data.byteLength, off + len)), ptr);
        dv().setInt32(allocPtr, 1, true);
        dv().setUint32(addrPtr, ptr, true);
        return 0;
      },
    };

    const proxy = new Proxy(handlers, {
      get: (target, prop: string) => (prop in target ? target[prop] : () => 0),
    });

    const { instance } = await WebAssembly.instantiate(wasmBytes, {
      env: proxy,
      wasi_snapshot_preview1: proxy,
    });
    exp = instance.exports as Record<string, any>;
    memory = exp.memory;

    exp.__wasm_call_ctors();
    if (exp.main(0, 0) !== 0) {
      throw new Error('textlayout_opt.wasm main() 引导失败');
    }

    const withUtf8 = <T>(str: string, fn: (ptr: number) => T): T => {
      const sp = exp.stackSave();
      try {
        const encoded = utf8Enc.encode(str);
        const ptr = exp.stackAlloc(encoded.length + 1);
        u8().set(encoded, ptr);
        u8()[ptr + encoded.length] = 0;
        return fn(ptr);
      } finally {
        exp.stackRestore(sp);
      }
    };

    const okSettings = withUtf8(
      JSON.stringify({
        IsWasmMsoLoggingEnabled: false,
        IsKnownGlyphCacheEnabled: false,
        IsPerCharacterLayoutBoundsEnabled: true,
        IsEastAsianLineBreakingEnabled: true,
        IsTextTabStopsEnabled: true,
        IsTextDecorationPrimitiveBoundsEnabled: true,
        IsCombinedTextDecorationsExportFixEnabled: true,
        IsTextOverflowClipEnabled: true,
        IsComplexScriptCharClassificationEnabled: true,
        IsScriptLanguageInferenceEnabled: true,
        IsPreserveHebrewRunLanguageEnabled: true,
        IsRichTextBidiCompatibilityEnabled: true,
        IsInlineBulletBidiFixEnabled: true,
        IsCharacterDirectionExportEnabled: true,
        IsMergedFontRangeFallbackFixEnabled: true,
        IsFontFallbackRetrievalEnabled: true,
        IsMissingGlyphFontFallbackEnabled: true,
        IsCorrectedFontNamesEnabled: true,
        IsTextGc2MultiColumnEnabled: true,
        DefaultFallbackFonts: options.fontConfig.defaultFallbackFonts,
      }),
      (ptr) => exp.TrySetWasmConfigurationSettings(ptr),
    );
    if (!okSettings) {
      throw new Error('TrySetWasmConfigurationSettings 失败');
    }

    const wbPtr = exp.CreateWordBreakDictionaryBuffer(wbBytes.byteLength);
    if (wbPtr) {
      u8().set(wbBytes, wbPtr);
      exp.TryCommitWordBreakDictionaries();
    }
    const tBoot = performance.now();

    const tf0 = performance.now();
    for (const asset of options.fontConfig.buffers) {
      if (asset.bytes.byteLength === 0) continue;
      const ptr = exp.CreateFontDataBuffer(asset.bytes.byteLength);
      if (ptr) {
        u8().set(asset.bytes, ptr);
      }
    }
    if (options.fontConfig.buffers.length > 0 && !exp.TryCommitLoadedFonts()) {
      throw new Error('TryCommitLoadedFonts 失败');
    }
    const tFont = performance.now();

    return new PptTextWasmEngine(
      options.wasmDir,
      exp,
      options.fontConfig,
      tBoot - t0,
      tFont - tf0,
    );
  }

  private readUtf8(ptr: number): string {
    if (!ptr) return '';
    const buf = new Uint8Array(this.memory.buffer);
    let end = ptr;
    while (buf[end]) end++;
    return this.utf8Dec.decode(buf.subarray(ptr, end));
  }

  private readUtf16(ptr: number): string {
    if (!ptr) return '';
    const buf = new Uint16Array(this.memory.buffer);
    const start = ptr >> 1;
    let end = start;
    while (buf[end]) end++;
    return Buffer.from(this.memory.buffer, ptr, (end - start) * 2).toString('utf16le');
  }

  private withUtf8<T>(str: string, fn: (ptr: number) => T): T {
    const sp = this.exp.stackSave();
    try {
      const encoded = this.utf8Enc.encode(str);
      const ptr = this.exp.stackAlloc(encoded.length + 1);
      const u8 = new Uint8Array(this.memory.buffer);
      u8.set(encoded, ptr);
      u8[ptr + encoded.length] = 0;
      return fn(ptr);
    } finally {
      this.exp.stackRestore(sp);
    }
  }

  private withUtf16<T>(str: string, fn: (ptr: number) => T): T {
    const sp = this.exp.stackSave();
    try {
      const encoded = Buffer.from(str, 'utf16le');
      const ptr = this.exp.stackAlloc(encoded.length + 2);
      const u8 = new Uint8Array(this.memory.buffer);
      const u16 = new Uint16Array(this.memory.buffer);
      u8.set(encoded, ptr);
      u16[(ptr + encoded.length) >> 1] = 0;
      return fn(ptr);
    } finally {
      this.exp.stackRestore(sp);
    }
  }

  private encodeRunStyle(r: RunStyleModel): Record<string, unknown> {
    const latinFamily = this.fontConfig.resolveFamily(r.latinFont, false);
    const eaFamily = this.fontConfig.resolveFamily(r.eastAsiaFont ?? r.latinFont, true);
    const szCentipts = Math.max(100, Math.min(400000, Math.round(r.szCentipts || 1800)));

    const out: Record<string, unknown> = {
      szField: szCentipts,
      szFieldSpecified: true,
      bField: r.bold,
      bFieldSpecified: true,
      iField: r.italic,
      iFieldSpecified: true,
      uField: r.underline,
      uFieldSpecified: true,
      utField: r.underline ? 2 : 0,
      utFieldSpecified: true,
      strikeField: r.strikethrough,
      strikeFieldSpecified: true,
      stField: r.strikethrough ? 1 : 0,
      stFieldSpecified: true,
      capField: r.cap === 'allCaps' ? 2 : r.cap === 'smallCaps' ? 1 : 0,
      capFieldSpecified: true,
      kernField: 1200,
      kernFieldSpecified: true,
      spcField: Math.round(r.charSpacingCentipts || 0),
      spcFieldSpecified: true,
      baselineField: Math.round(r.baselinePct || 0),
      baselineFieldSpecified: true,
      rtlField: r.rtl,
      rtlFieldSpecified: true,
      latinField: { typefaceField: latinFamily, charsetField: 0 },
      eaField: { typefaceField: eaFamily, charsetField: 0 },
      csField: { typefaceField: latinFamily, charsetField: 0 },
    };

    if (r.language) out.langField = r.language;
    if (argbAlphaRatio(r.colorArgb) <= 0.005) {
      out.noFillField = {};
    } else {
      out.rawSolidFillField = { srgbClrField: { valField: argbToRgbTriple(r.colorArgb) } };
    }
    if (r.highlightArgb !== undefined && argbAlphaRatio(r.highlightArgb) > 0.01) {
      out.highlightField = { srgbClrField: { valField: argbToRgbTriple(r.highlightArgb) } };
    }
    return out;
  }

  private buildRequest(options: {
    body: TextBodyModel;
    boxStyle: TextBoxStyleModel;
    frameWidthEmu: number;
    frameHeightEmu: number;
    slideWidthEmu: number;
    slideHeightEmu: number;
    shapeNodeType: string;
    overrideFontScalePct?: number;
    overrideLnSpcRedPct?: number;
  }): Record<string, unknown> {
    const { body, boxStyle } = options;
    const bodyPrField: Record<string, unknown> = {
      lInsField: Math.max(0, Math.round(boxStyle.lInsEmu)),
      tInsField: Math.max(0, Math.round(boxStyle.tInsEmu)),
      rInsField: Math.max(0, Math.round(boxStyle.rInsEmu)),
      bInsField: Math.max(0, Math.round(boxStyle.bInsEmu)),
      anchorField: mapAnchorToEnum(boxStyle.anchor),
      anchorCtrField: boxStyle.centerAnchor,
      anchorCtrFieldSpecified: true,
      vertField: mapVertToEnum(boxStyle.direction),
      // 重要：0=None (不折行), 1=Square (折行)
      wrapField: boxStyle.wrapText ? 1 : 0,
      horzOverflowField: boxStyle.horizontalOverflow === 'clip' ? 1 : 0,
      vertOverflowField:
        boxStyle.verticalOverflow === 'clip' ? 2 : boxStyle.verticalOverflow === 'ellipsis' ? 1 : 0,
      rotField: Math.round((boxStyle.rotationDeg || 0) * 60000),
      spcFirstLastParaField: boxStyle.useParagraphSpacing,
      uprightField: boxStyle.upright,
      uprightFieldSpecified: true,
    };

    if (boxStyle.columnCount && boxStyle.columnCount > 1) {
      bodyPrField.numColField = Math.min(16, boxStyle.columnCount);
      bodyPrField.numColFieldSpecified = true;
      bodyPrField.spcColField = Math.max(0, Math.round(boxStyle.columnSpacingEmu ?? 0));
      bodyPrField.spcColFieldSpecified = true;
      if (boxStyle.rtlColumns !== undefined) {
        bodyPrField.rtlColField = boxStyle.rtlColumns;
        bodyPrField.rtlColFieldSpecified = true;
      }
    }

    if (boxStyle.autoFit === 'shape') {
      bodyPrField.spAutoFitField = {};
    } else if (boxStyle.autoFit === 'normal' || options.overrideFontScalePct !== undefined) {
      const fScale = Math.max(
        1000,
        Math.min(100000, Math.round(options.overrideFontScalePct ?? boxStyle.fontScale * 100000)),
      );
      const lnRed = Math.max(
        0,
        Math.min(100000, Math.round(options.overrideLnSpcRedPct ?? boxStyle.lineSpacingReduction * 100000)),
      );
      bodyPrField.normAutofitField = { fontScaleField: fScale, lnSpcReductionField: lnRed };
    } else {
      bodyPrField.noAutofitField = {};
    }

    const pField = (body.paragraphs.length > 0 ? body.paragraphs : []).map((p) => {
      const pPr = p.pPr;
      const pPrField: Record<string, unknown> = {
        lvlField: Math.max(0, Math.min(8, pPr.level)),
        lvlFieldSpecified: true,
        algnField: mapAlignmentToEnum(pPr.alignment),
        algnFieldSpecified: true,
        marLField: Math.max(0, Math.round(pPr.marginLeftEmu)),
        marLFieldSpecified: true,
        marRField: Math.max(0, Math.round(pPr.marginRightEmu)),
        marRFieldSpecified: true,
        indentField: Math.round(pPr.indentEmu),
        indentFieldSpecified: true,
        defTabSzField: Math.max(91440, Math.round(pPr.defaultTabSizeEmu || 914400)),
        defTabSzFieldSpecified: true,
        rtlField: pPr.rtl,
        rtlFieldSpecified: true,
        eaLnBrkField: pPr.eaLnBrk,
        eaLnBrkFieldSpecified: true,
        latinLnBrkField: pPr.latinLnBrk,
        latinLnBrkFieldSpecified: true,
        hangingPunctField: pPr.hangingPunct,
        hangingPunctFieldSpecified: true,
        fontAlgnField: mapFontAlignToEnum(pPr.fontAlignment),
        fontAlgnFieldSpecified: true,
        defRPrField: this.encodeRunStyle(pPr.defRPr),
      };

      const lnSpc = encodeSpacing(pPr.lineSpacing);
      if (lnSpc) pPrField.lnSpcField = lnSpc;
      const spcBef = encodeSpacing(pPr.spaceBefore);
      if (spcBef) pPrField.spcBefField = spcBef;
      const spcAft = encodeSpacing(pPr.spaceAfter);
      if (spcAft) pPrField.spcAftField = spcAft;

      if (pPr.tabStops && pPr.tabStops.length > 0) {
        pPrField.tabLstField = pPr.tabStops.map((ts) => ({
          posField: Math.max(0, Math.round(ts.posEmu)),
          posFieldSpecified: true,
          algnField: mapTabAlignToEnum(ts.alignment),
          algnFieldSpecified: true,
        }));
      }

      const blt = pPr.bullet;
      if (!blt || blt.kind === 'none') {
        pPrField.buNoneField = {};
      } else if (blt.kind === 'char') {
        pPrField.buCharField = { charField: blt.char || '\u2022' };
      } else if (blt.kind === 'autoNum') {
        pPrField.buAutoNumField = {
          typeField: blt.schemeId ?? 8,
          startAtField: Math.max(1, blt.startAt ?? 1),
        };
      }
      if (blt && blt.kind !== 'none') {
        if (blt.colorArgb !== undefined) {
          pPrField.buClrField = { srgbClrField: { valField: argbToRgbTriple(blt.colorArgb) } };
        } else {
          pPrField.buClrTxField = {};
        }
        if (blt.sizePct100k !== undefined) {
          pPrField.buSzPctField = { valField: blt.sizePct100k, valFieldSpecified: true };
        } else if (blt.sizeCentipts !== undefined) {
          pPrField.buSzPtsField = { valField: blt.sizeCentipts, valFieldSpecified: true };
        } else {
          pPrField.buSzTxField = {};
        }
        if (blt.font) {
          pPrField.buFontField = {
            typefaceField: this.fontConfig.resolveFamily(blt.font, false),
            charsetField: 0,
          };
        } else {
          pPrField.buFontTxField = {};
        }
      }

      const itemsField = p.runs.map((run) => {
        const cleanText = sanitizeUtf16RunText(run.text);
        if (run.kind === 'field') {
          return {
            __type: 2,
            idField: run.id || '{SLIDENUM}',
            tField: cleanText,
            rPrField: this.encodeRunStyle(run.rPr),
          };
        }
        return {
          __type: 0,
          tField: cleanText,
          rPrField: this.encodeRunStyle(run.rPr),
        };
      });

      return {
        pPrField,
        itemsField,
        endParaRPrField: this.encodeRunStyle(p.endParaRPr),
      };
    });

    // 若所有段落都空内容，则保底追加零宽空格避免 Wasm 返回空列表
    const hasAnyChars = pField.some((p) => (p.itemsField as { tField?: string }[]).some((r) => (r.tField?.length ?? 0) > 0));
    if (pField.length > 0 && !hasAnyChars) {
      const first = pField[0];
      first.itemsField = [
        { __type: 0, tField: '\u200b', rPrField: first.endParaRPrField },
      ];
    }

    return {
      webTextBody: { bodyPrField, pField },
      transform2D: {
        pos: { x: 0, y: 0 },
        size: {
          width: Math.max(12700, Math.round(options.frameWidthEmu)),
          height: Math.max(12700, Math.round(options.frameHeightEmu)),
        },
        flip: { x: false, y: false },
        rot: 0,
      },
      renderedSlideWidth: Math.max(12700, Math.round(options.slideWidthEmu)),
      renderedSlideHeight: Math.max(12700, Math.round(options.slideHeightEmu)),
      shapeNodeType: options.shapeNodeType,
      correlationId: 'pptweb-offline',
    };
  }

  getLineBreaks(req: Record<string, unknown>): {
    responseCode: string;
    response: number[];
    inkClip?: boolean;
    visibleLineCount?: number;
  } {
    const rawStr = this.withUtf8(JSON.stringify(req), (ptr) => {
      const outPtr = this.exp.GetLineBreaksProxy(ptr);
      if (!outPtr) return '{"responseCode":"NullPtr","response":[]}';
      try {
        return this.readUtf8(outPtr);
      } finally {
        this.exp.DeleteCharArray(outPtr);
      }
    });
    return JSON.parse(rawStr);
  }

  layoutShapeText(options: {
    body: TextBodyModel;
    boxStyle: TextBoxStyleModel;
    frameWidthEmu: number;
    frameHeightEmu: number;
    slideWidthEmu: number;
    slideHeightEmu: number;
    shapeNodeType?: string;
  }): DecodedShapeTextLayout {
    const { body, boxStyle } = options;
    const nodeType = options.shapeNodeType ?? 'ShapeNode';

    // 处理 normAutofit：当作者未固定小于 100% 的字号比例时，用 GetLineBreaksProxy 检查溢出并逐级微调
    let appliedScalePct: number | undefined;
    let appliedLnSpcRedPct: number | undefined;
    if (boxStyle.autoFit === 'normal') {
      const authoredPct = Math.round((boxStyle.fontScale || 1) * 100000);
      if (authoredPct >= 99999 && body.paragraphs.length > 0) {
        const probeReq = this.buildRequest({
          body,
          boxStyle: { ...boxStyle, verticalOverflow: 'clip' },
          frameWidthEmu: options.frameWidthEmu,
          frameHeightEmu: options.frameHeightEmu,
          slideWidthEmu: options.slideWidthEmu,
          slideHeightEmu: options.slideHeightEmu,
          shapeNodeType: nodeType,
          overrideFontScalePct: 100000,
          overrideLnSpcRedPct: 0,
        });
        const lb = this.getLineBreaks(probeReq);
        if (lb.inkClip) {
          for (const [fScale, lnRed] of [
            [90000, 10000],
            [82500, 15000],
            [75000, 20000],
            [67500, 20000],
            [60000, 20000],
            [52500, 20000],
            [45000, 20000],
          ]) {
            const testReq = this.buildRequest({
              body,
              boxStyle: { ...boxStyle, verticalOverflow: 'clip' },
              frameWidthEmu: options.frameWidthEmu,
              frameHeightEmu: options.frameHeightEmu,
              slideWidthEmu: options.slideWidthEmu,
              slideHeightEmu: options.slideHeightEmu,
              shapeNodeType: nodeType,
              overrideFontScalePct: fScale,
              overrideLnSpcRedPct: lnRed,
            });
            const res = this.getLineBreaks(testReq);
            appliedScalePct = fScale;
            appliedLnSpcRedPct = lnRed;
            if (!res.inkClip) break;
          }
        }
      }
    }

    const req = this.buildRequest({
      body,
      boxStyle,
      frameWidthEmu: options.frameWidthEmu,
      frameHeightEmu: options.frameHeightEmu,
      slideWidthEmu: options.slideWidthEmu,
      slideHeightEmu: options.slideHeightEmu,
      shapeNodeType: nodeType,
      overrideFontScalePct: appliedScalePct,
      overrideLnSpcRedPct: appliedLnSpcRedPct,
    });

    const rawUtf16 = this.withUtf16(JSON.stringify(req), (ptr) => {
      const outPtr = this.exp.GetShapeBuilderTextDetailsProxy(ptr);
      if (!outPtr) return '{"responseCode":"NullPtr"}';
      try {
        return this.readUtf16(outPtr);
      } finally {
        this.exp.DeleteCharArray(outPtr);
      }
    });

    const parsed = JSON.parse(rawUtf16, wasmJsonReviver) as any;
    const projection = projectShapeText(body);
    const glyphStore = new Map<string, GlyphVectorEntry>();
    for (const g of parsed?.glyphStore?.glyphStore?.g ?? []) {
      const key = `${g.f}::${g.g}`;
      glyphStore.set(key, {
        fontInfo: g.f,
        glyphId: Number(g.g),
        svgD: parseGlyphPtsToSvgD(String(g.p?.pts ?? '')),
      });
    }

    const rd = parsed?.renderDataText?.renderDataText ?? {};
    const ltf = rd.ltfxfrm ?? {};
    const frameOriginX = Number(ltf.t?.x ?? 0) / EMU_PER_PX;
    const frameOriginY = Number(ltf.t?.y ?? 0) / EMU_PER_PX;
    const frameAngleDeg = Number(ltf.r ?? 0) / 60000;
    const framePivotX = Number(ltf.pt?.x ?? 0) / EMU_PER_PX;
    const framePivotY = Number(ltf.pt?.y ?? 0) / EMU_PER_PX;

    const clipRaw = rd.c;
    const clipRect = clipRaw
      ? {
          left: clipRaw.l?.v !== undefined ? Number(clipRaw.l.v) : undefined,
          top: clipRaw.t?.v !== undefined ? Number(clipRaw.t.v) : undefined,
          right: clipRaw.r?.v !== undefined ? Number(clipRaw.r.v) : undefined,
          bottom: clipRaw.b?.v !== undefined ? Number(clipRaw.b.v) : undefined,
        }
      : undefined;

    const linesOut: PlacedTextLine[] = [];
    const bulletsOut: PlacedBullet[] = [];
    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;

    const wasmParas: any[] = rd.p ?? [];
    const p0 = wasmParas[0];
    const p0l0 = p0?.l?.[0];
    const bltBaseX = Number(p0?.o?.x ?? 0) + Number(p0l0?.o?.x ?? 0);
    const bltBaseY = Number(p0?.o?.y ?? 0) + Number(p0l0?.o?.y ?? 0);
    for (let pIdx = 0; pIdx < wasmParas.length; pIdx++) {
      const wp = wasmParas[pIdx];
      const pOx = Number(wp.o?.x ?? 0);
      const pOy = Number(wp.o?.y ?? 0);
      const shapeCpBase = projection.paragraphs[pIdx]?.shapeCpStart ?? 0;
      const paraSrc = body.paragraphs[pIdx];

      const fipr: RangeLookup<string>[] = (wp.fipr ?? []).map((e: any) => ({
        start: Number(e.range?.cp ?? 0),
        end: Number(e.range?.cp ?? 0) + Number(e.range?.len ?? 0),
        value: String(e.fontInfo ?? ''),
      }));
      const gspr: RangeLookup<number>[] = (wp.gspr ?? []).map((e: any) => ({
        start: Number(e.rng?.cp ?? 0),
        end: Number(e.rng?.cp ?? 0) + Number(e.rng?.len ?? 0),
        value: Number(e.s?.x ?? e.s?.y ?? 18 * 12700),
      }));
      const spr: RangeLookup<{ color: string; opacity: number }>[] = (wp.spr ?? []).map((e: any) => {
        const hex = e.style?.fillBrsh?.s?.clr as string | undefined;
        return {
          start: Number(e.range?.cp ?? 0),
          end: Number(e.range?.cp ?? 0) + Number(e.range?.len ?? 0),
          value: wasmHexRgbaToCss(hex),
        };
      });

      const wLines: any[] = wp.l ?? [];
      if (wp.blt && wLines.length > 0) {
        const blt = wp.blt;
        // textlayout_opt.wasm 将所有段落的 blt.c.g[].gi[].o 统一编码为相对首段首行原点 (p[0].o + p[0].l[0].o) 的偏移
        const bx = bltBaseX;
        const by = bltBaseY;
        const bltColor = wasmHexRgbaToCss(blt.style?.fillBrsh?.s?.clr);
        const bltFont = String(blt.fi ?? fipr[0]?.value ?? '');
        const bltScale = Number(gspr[0]?.value ?? (paraSrc?.runs[0]?.rPr.fontSizePt ?? 18) * 12700);
        const bltGlyphs: PlacedGlyphInstance[] = [];
        for (const gRun of blt.c?.g ?? []) {
          const fi = String(gRun.fi?.v ?? bltFont);
          for (const gi of gRun.gi ?? []) {
            bltGlyphs.push({
              fontInfo: fi,
              glyphId: Number(gi.g),
              offsetX: Number(gi.o?.x ?? 0) / EMU_PER_PX,
              offsetY: Number(gi.o?.y ?? 0) / EMU_PER_PX,
              sizeEmu: Number(gi.s?.x ?? bltScale),
              color: bltColor.color,
              opacity: bltColor.opacity,
            });
          }
        }
        bulletsOut.push({ baselineX: bx, baselineY: by, glyphs: bltGlyphs });
      }

      for (const wl of wLines) {
        const rngCp = Number(wl.rng?.cp ?? 0);
        const rngLen = Number(wl.rng?.len ?? 0);
        const lx = pOx + Number(wl.o?.x ?? 0);
        const ly = pOy + Number(wl.o?.y ?? 0);
        const lbnd = {
          left: Number(wl.lbnd?.l ?? 0),
          top: Number(wl.lbnd?.t ?? -16),
          right: Number(wl.lbnd?.r ?? 0),
          bottom: Number(wl.lbnd?.b ?? 4),
        };
        minX = Math.min(minX, lx + lbnd.left);
        minY = Math.min(minY, ly + lbnd.top);
        maxX = Math.max(maxX, lx + lbnd.right);
        maxY = Math.max(maxY, ly + lbnd.bottom);

        const chars: PlacedCharBox[] = [];
        if (Array.isArray(wl.c)) {
          for (let ci = 0; ci < wl.c.length; ci++) {
            const wc = wl.c[ci];
            const paraCp = rngCp + ci;
            const charColor = findInRanges(spr, paraCp) ?? { color: '#000000', opacity: 1 };
            const charFont = findInRanges(fipr, paraCp) ?? '';
            const charScale = findInRanges(gspr, paraCp) ?? 18 * 12700;
            const charGlyphs: PlacedGlyphInstance[] = [];
            for (const gRun of wc.g ?? []) {
              const fi = String(gRun.fi?.v ?? charFont);
              for (const gi of gRun.gi ?? []) {
                charGlyphs.push({
                  fontInfo: fi,
                  glyphId: Number(gi.g),
                  offsetX: Number(gi.o?.x ?? 0) / EMU_PER_PX,
                  offsetY: Number(gi.o?.y ?? 0) / EMU_PER_PX,
                  sizeEmu: Number(gi.s?.x ?? charScale),
                  color: charColor.color,
                  opacity: charColor.opacity,
                });
              }
            }
            chars.push({
              shapeCp: shapeCpBase + paraCp,
              paragraphIndex: pIdx,
              paragraphCp: paraCp,
              left: Number(wc.lb?.l ?? 0),
              top: Number(wc.lb?.t ?? lbnd.top),
              right: Number(wc.lb?.r ?? 0),
              bottom: Number(wc.lb?.b ?? lbnd.bottom),
              isWhitespace: Boolean(wc.w?.v),
              glyphs: charGlyphs,
            });
          }
        } else if (typeof wl.s?.v === 'string' && wl.s.v.length > 0) {
          // 解析紧凑字符串格式："<glyphId|W>L<left>R<right>;..."
          const parts = (wl.s.v as string).split(';');
          for (let ci = 0; ci < parts.length; ci++) {
            const tok = parts[ci];
            if (!tok) continue;
            const paraCp = rngCp + ci;
            const wMatch = /^W?L([-0-9.eE]+)R([-0-9.eE]+)$/.exec(tok);
            if (tok.startsWith('W') && wMatch) {
              chars.push({
                shapeCp: shapeCpBase + paraCp,
                paragraphIndex: pIdx,
                paragraphCp: paraCp,
                left: Number(wMatch[1]),
                top: lbnd.top,
                right: Number(wMatch[2]),
                bottom: lbnd.bottom,
                isWhitespace: true,
                glyphs: [],
              });
              continue;
            }
            const gMatch = /^(-?\d+)L([-0-9.eE]+)R([-0-9.eE]+)$/.exec(tok);
            if (gMatch) {
              const gid = Number(gMatch[1]);
              const left = Number(gMatch[2]);
              const right = Number(gMatch[3]);
              const charColor = findInRanges(spr, paraCp) ?? { color: '#000000', opacity: 1 };
              const charFont = findInRanges(fipr, paraCp) ?? '';
              const charScale = findInRanges(gspr, paraCp) ?? 18 * 12700;
              chars.push({
                shapeCp: shapeCpBase + paraCp,
                paragraphIndex: pIdx,
                paragraphCp: paraCp,
                left,
                top: lbnd.top,
                right,
                bottom: lbnd.bottom,
                isWhitespace: false,
                glyphs:
                  gid > 0
                    ? [
                        {
                          fontInfo: charFont,
                          glyphId: gid,
                          offsetX: left,
                          offsetY: 0,
                          sizeEmu: charScale,
                          color: charColor.color,
                          opacity: charColor.opacity,
                        },
                      ]
                    : [],
              });
            }
          }
        }

        // 计算行内下划线/删除线/高亮跨度（来自 wp.stkspr 与行内 char boxes 的交集）
        const lineStrokes: PlacedTextStroke[] = [];
        for (const stkEntry of wp.stkspr ?? []) {
          const sStart = Number(stkEntry.range?.cp ?? 0);
          const sEnd = sStart + Number(stkEntry.range?.len ?? 0);
          const overlapStart = Math.max(rngCp, sStart);
          const overlapEnd = Math.min(rngCp + rngLen, sEnd);
          if (overlapEnd <= overlapStart) continue;
          const matchingChars = chars.filter((c) => c.paragraphCp >= overlapStart && c.paragraphCp < overlapEnd);
          if (matchingChars.length === 0) continue;
          const sx0 = Math.min(...matchingChars.map((c) => c.left));
          const sx1 = Math.max(...matchingChars.map((c) => c.right));
          if (sx1 <= sx0) continue;
          for (const ts of stkEntry.textStrokeList ?? []) {
            const stType = String(ts.type ?? 'singleLine');
            const vCenter = Number(ts.verticalCenter ?? 2);
            const thick = Math.max(0.75, Number(ts.thickness ?? 1.5));
            const stColor = wasmHexRgbaToCss(ts.style?.fillBrsh?.s?.clr);
            lineStrokes.push({
              kind: stType === 'highlighter' ? 'highlight' : vCenter < 0 ? 'strike' : 'underline',
              styleType: stType,
              startX: sx0,
              endX: sx1,
              yOffsetPx: vCenter,
              thicknessPx: thick,
              color: stColor.color,
              opacity: stColor.opacity,
            });
          }
        }

        linesOut.push({
          paragraphIndex: pIdx,
          rangeStartInPara: rngCp,
          rangeLengthInPara: rngLen,
          shapeCpStart: shapeCpBase + rngCp,
          baselineX: lx,
          baselineY: ly,
          bounds: lbnd,
          effectiveAscent: Number(wl.ea ?? 16),
          effectiveDescent: Number(wl.ed ?? 4),
          chars,
          strokes: lineStrokes,
        });
      }
    }

    return {
      responseCode: String(parsed?.responseCode ?? 'Unknown'),
      appliedFontScale: appliedScalePct !== undefined ? appliedScalePct / 100000 : boxStyle.fontScale,
      frameOriginX,
      frameOriginY,
      frameAngleDeg,
      framePivotX,
      framePivotY,
      clipRect,
      totalWidthPx: Number.isFinite(minX) ? Math.max(0, maxX - minX) : 0,
      totalHeightPx: Number.isFinite(minY) ? Math.max(0, maxY - minY) : 0,
      lines: linesOut,
      bullets: bulletsOut,
      glyphStore,
    };
  }

  /** 按文本局部坐标执行与 PPT Web `alq` 等价的两级字符命中测试 */
  hitTest(layout: DecodedShapeTextLayout, body: TextBodyModel, frameLocalX: number, frameLocalY: number): TextHitTestResult | null {
    if (layout.lines.length === 0) return null;
    const lx = frameLocalX - layout.frameOriginX;
    const ly = frameLocalY - layout.frameOriginY;

    let bestLineIdx = 0;
    let bestLineDist = Infinity;
    for (let i = 0; i < layout.lines.length; i++) {
      const ln = layout.lines[i];
      const top = ln.baselineY + ln.bounds.top;
      const bottom = ln.baselineY + ln.bounds.bottom;
      const dist = ly < top ? top - ly : ly > bottom ? ly - bottom : 0;
      if (dist < bestLineDist) {
        bestLineDist = dist;
        bestLineIdx = i;
      }
    }

    const line = layout.lines[bestLineIdx];
    const relX = lx - line.baselineX;
    const projection = projectShapeText(body);

    if (line.chars.length === 0) {
      const mapped = mapShapeCpToParagraph(projection, line.shapeCpStart);
      return {
        shapeCp: line.shapeCpStart,
        paragraphIndex: mapped.paragraphIndex,
        paragraphCp: mapped.paragraphCp,
        lineIndex: bestLineIdx,
        isAnchoredToPrevious: false,
        charBoundsFramePx: {
          left: layout.frameOriginX + line.baselineX + line.bounds.left,
          top: layout.frameOriginY + line.baselineY + line.bounds.top,
          right: layout.frameOriginX + line.baselineX + line.bounds.right,
          bottom: layout.frameOriginY + line.baselineY + line.bounds.bottom,
        },
      };
    }

    let chosenCharIdx = 0;
    let bestDistX = Infinity;
    for (let i = 0; i < line.chars.length; i++) {
      const c = line.chars[i];
      const dist = relX < c.left ? c.left - relX : relX > c.right ? relX - c.right : 0;
      if (dist < bestDistX) {
        bestDistX = dist;
        chosenCharIdx = i;
      }
    }

    const c = line.chars[chosenCharIdx];
    const midX = (c.left + c.right) * 0.5;
    const isRightHalf = relX >= midX;
    const shapeCp = isRightHalf ? c.shapeCp + 1 : c.shapeCp;
    const mapped = mapShapeCpToParagraph(projection, shapeCp);

    return {
      shapeCp,
      paragraphIndex: mapped.paragraphIndex,
      paragraphCp: mapped.paragraphCp,
      lineIndex: bestLineIdx,
      isAnchoredToPrevious: isRightHalf,
      charBoundsFramePx: {
        left: layout.frameOriginX + line.baselineX + c.left,
        top: layout.frameOriginY + line.baselineY + c.top,
        right: layout.frameOriginX + line.baselineX + c.right,
        bottom: layout.frameOriginY + line.baselineY + c.bottom,
      },
    };
  }
}

export { PX_PER_PT };
