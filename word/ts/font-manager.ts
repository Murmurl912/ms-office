/**
 * Word Web 字体注册表、OpenType `OS/2` 度量提取、中英字体族别名映射与文档内嵌 SFNT 字体管理。
 *
 * 严格生成 `line-core.wasm` `fontCatalogDownloaded` 所需的 `MIc` 二进制目录，
 * 支持本地 TTF/OTF/TTC 目录、`fonts_manifest.json` 清单以及 DOCX `fontTable` 解混淆后的内存 SFNT 字体。
 */

import fs from 'node:fs';
import path from 'node:path';
import { BinaryWriter } from './binary-codec.ts';
import type { EmbeddedFontRecord } from './model-schema.ts';

export interface TtfOs2Metadata {
  panose: number[]; // 10 × u8
  unicodeBitfield: number[]; // 4 × u32
  codepageBitfield: number[]; // 2 × u32
}

export interface FontCatalogFaceRecord {
  /** `(weight << 16) | (stretch=5 << 8) | (italic ? 2 : 0)`（对应 `main.js` `Wjc`）。 */
  variantWord: number;
  guid: string;
  fullName: string;
  unicodeBitfield: number[];
  codepageBitfield: number[];
  panose: number[];
}

export interface FontCatalogFamilyEntry {
  familyName: string;
  faces: FontCatalogFaceRecord[];
}

export interface FontRegistry {
  /** `guid -> 本地文件路径或内存字节` */
  readonly sourcesByGuid: Map<string, string | Uint8Array>;
  readonly defaultGuid: string;
  readonly catalogEntries: FontCatalogFamilyEntry[];
  loadFontBytes(guid: string): Uint8Array | null;
}

/**
 * 常见中英文、方正公文、港台日韩与公开替代字体族别名表（对齐 `packages/text_layout` `officeFontSubstitutes`）。
 *
 * 注册任意宿主字体族时，会同步将其映射到的别名族一并写入 `MIc` 字体目录，
 * 确保无论是内部原字体环境还是开源替代字体环境都能零漏字命中。
 */
export const FONT_FAMILY_ALIASES: Readonly<Record<string, readonly string[]>> = {
  SimSun: ['宋体', '方正宋体', 'Noto Serif SC', 'Noto Serif CJK SC', '思源宋体'],
  NSimSun: ['新宋体'],
  SimHei: [
    '黑体',
    'Heiti SC',
    'Heiti TC',
    '黑体-简',
    '黑体-繁',
    '黑體-簡',
    '黑體-繁',
    '华文黑体',
    'STHeiti',
    '方正黑体',
    '方正黑体简体',
    '方正黑体_GBK',
  ],
  'FZHei-B01S': ['方正黑体', '方正黑体简体', '方正黑体_GBK'],
  'FZXiaoBiaoSong-B05S': ['方正小标宋简体', '方正小标宋_GBK', '小标宋', '小标宋简体'],
  'Microsoft YaHei': [
    '微软雅黑',
    'Microsoft YaHei UI',
    '微软雅黑 UI',
    'PingFang SC',
    '苹方',
    '苹方-简',
    '蘋方-簡',
    'Noto Sans SC',
    'Noto Sans CJK SC',
    'Noto Sans Mono CJK SC',
    'Noto Sans CJK JP',
    'Noto Sans Mono CJK JP',
    'Noto Sans Mono CJK JP Regular',
    '思源黑体',
  ],
  'Microsoft JhengHei': ['微軟正黑體', '微軟正黑體 Light', 'PingFang TC', '苹方-繁', '蘋方-繁', 'Noto Sans TC'],
  KaiTi: [
    '楷体',
    '楷体_GB2312',
    'KaiTi_GB2312',
    'STKaiti',
    '华文楷体',
    'Kaiti SC',
    'Kaiti TC',
    '楷体-简',
    '楷体-繁',
    '楷體-簡',
    '楷體-繁',
    '方正楷体',
    '方正楷体简体',
    '方正楷体_GBK',
  ],
  KaiTiGB2312: ['楷体_GB2312', 'KaiTi_GB2312', '楷体'],
  FangSong: ['仿宋', '仿宋_GB2312', 'FangSong_GB2312', 'STFangsong', '华文仿宋', 'FZFangSong-Z02', '方正仿宋', '方正仿宋简体', '方正仿宋_GBK'],
  FangSongGB2312: ['仿宋_GB2312', 'FangSong_GB2312', '仿宋'],
  'FZFangSong-Z02': ['FangSong', '仿宋', '仿宋_GB2312', '方正仿宋', '方正仿宋简体', '方正仿宋_GBK'],
  'FZFangSong-Z02S': ['方正仿宋简体', '方正仿宋', '方正仿宋_GBK'],
  'DFKai-SB': ['標楷體', '華康楷書體', '華康楷書體W5', '華康楷書體W5(P)'],
  'LXGW WenKai TC': ['標楷體', 'DFKai-SB', '華康楷書體', '華康楷書體W5', '華康楷書體W5(P)'],
  LXGWWenKaiTC: ['LXGW WenKai TC', '標楷體', 'DFKai-SB'],
  DengXian: ['等线'],
  'DengXian Light': ['等线 Light'],
  DengXianLight: ['DengXian Light', '等线 Light'],
  LiSu: ['隶书'],
  YouYuan: ['幼圆'],
  STSong: ['华文宋体', 'Songti SC', 'Songti TC', 'Songti SC Bold', 'Songti TC Bold', '宋体-简', '宋体-繁', '宋體-簡', '宋體-繁'],
  PMingLiU: ['新細明體', 'Noto Serif TC', '華康宋體', '華康中明體'],
  MingLiU: ['細明體'],
  STXihei: ['华文细黑'],
  STZhongsong: ['华文中宋', '方正小标宋_GBK', '方正小标宋简体'],
  STXinwei: ['华文新魏'],
  STXingkai: ['华文行楷'],
  MSGothic: ['MS Gothic', 'ＭＳ ゴシック', 'MS PGothic', 'ＭＳ Ｐゴシック', 'MS UI Gothic', 'Yu Gothic', '游ゴシック', 'Noto Sans Mono CJK JP', 'Noto Sans CJK JP'],
  'MS Gothic': ['ＭＳ ゴシック', 'MS PGothic', 'ＭＳ Ｐゴシック', 'MS UI Gothic', 'Yu Gothic', '游ゴシック', 'Noto Sans Mono CJK JP', 'Noto Sans CJK JP'],
  MSMincho: ['MS Mincho', 'ＭＳ 明朝', 'MS PMincho', 'ＭＳ Ｐ明朝', 'Yu Mincho', '游明朝'],
  'MS Mincho': ['ＭＳ 明朝', 'MS PMincho', 'ＭＳ Ｐ明朝', 'Yu Mincho', '游明朝'],
  MalgunGothic: ['Malgun Gothic', '맑은 고딕'],
  'Malgun Gothic': ['맑은 고딕'],
  Batang: ['바탕'],
  Dotum: ['돋움'],
  Gulim: ['굴림'],
  Arial: ['Helvetica', 'Helvetica Neue', 'Lucida Sans', 'Geneva', 'Liberation Sans'],
  'Arial Unicode MS': ['ArialUnicodeMS', 'Lucida Sans Unicode'],
  ArialUnicodeMS: ['Arial Unicode MS', 'Lucida Sans Unicode'],
  'Times New Roman': ['Times', 'TimesNewRoman', 'Liberation Serif'],
  TimesNewRoman: ['Times New Roman', 'Times'],
  'Courier New': ['Courier', 'CourierNew', 'Liberation Mono'],
  CourierNew: ['Courier New', 'Courier'],
  // 开源替代字体环境反向覆盖
  'Noto Sans SC': ['微软雅黑', 'Microsoft YaHei', '黑体', 'SimHei', '等线', 'DengXian', 'PingFang SC', 'Heiti SC', 'Noto Sans CJK SC', 'Noto Sans Mono CJK JP'],
  'Noto Serif SC': ['宋体', 'SimSun', '新宋体', 'NSimSun', '仿宋', 'FangSong', '仿宋_GB2312', '楷体', 'KaiTi', '楷体_GB2312', '华文宋体', 'STSong', 'Songti SC', 'Songti TC', '方正小标宋简体', '方正小标宋_GBK', '方正仿宋简体'],
  'Noto Sans TC': ['微軟正黑體', 'Microsoft JhengHei', 'PingFang TC'],
  'Noto Serif TC': ['新細明體', 'PMingLiU', '細明體', 'MingLiU'],
  Carlito: ['Calibri', 'Calibri Light', 'Aptos', 'Aptos Narrow', 'Aptos Display'],
  Caladea: ['Cambria'],
  'Liberation Sans': ['Arial', 'Helvetica', 'Helvetica Neue', 'Segoe UI', 'Tahoma'],
  'Liberation Serif': ['Times New Roman', 'Times', 'Book Antiqua', 'Palatino'],
  'Liberation Mono': ['Courier New', 'Courier', 'Consolas'],
};

/**
 * 解析 TrueType/OpenType/TTC 字体的 `OS/2` 表，提取 `panose`、`ulUnicodeRange1..4` 与 `ulCodePageRange1..2`。
 */
export function parseTtfOs2Metadata(buf: Uint8Array): TtfOs2Metadata {
  const fallback: TtfOs2Metadata = {
    panose: [0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
    unicodeBitfield: [0xffffffff, 0xffffffff, 0xffffffff, 0xffffffff],
    codepageBitfield: [0xffffffff, 0xffffffff],
  };
  if (buf.byteLength < 16) return fallback;
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  let sfntOffset = 0;
  const tag0 = dv.getUint32(0, false);
  // TTC 字体集合（'ttcf' = 0x74746366）取第 0 个字面的 SFNT 表目录
  if (tag0 === 0x74746366 && buf.byteLength >= 16) {
    const numFonts = dv.getUint32(8, false);
    if (numFonts > 0) sfntOffset = dv.getUint32(12, false);
  }
  if (sfntOffset + 12 > buf.byteLength) return fallback;
  const numTables = dv.getUint16(sfntOffset + 4, false);
  let os2Offset = -1;
  let os2Length = 0;
  for (let i = 0; i < numTables; i++) {
    const rec = sfntOffset + 12 + i * 16;
    if (rec + 16 > buf.byteLength) break;
    const tag = dv.getUint32(rec, false);
    if (tag === 0x4f532f32) {
      // 'OS/2'
      os2Offset = dv.getUint32(rec + 8, false);
      os2Length = dv.getUint32(rec + 12, false);
      break;
    }
  }
  if (os2Offset < 0 || os2Length < 58 || os2Offset + Math.min(os2Length, 78) > buf.byteLength) {
    return fallback;
  }
  const panose: number[] = [];
  for (let i = 0; i < 10; i++) {
    panose.push(dv.getUint8(os2Offset + 32 + i));
  }
  const unicodeBitfield = [
    dv.getUint32(os2Offset + 42, false),
    dv.getUint32(os2Offset + 46, false),
    dv.getUint32(os2Offset + 50, false),
    dv.getUint32(os2Offset + 54, false),
  ];
  const codepageBitfield =
    os2Length >= 86 && os2Offset + 86 <= buf.byteLength
      ? [dv.getUint32(os2Offset + 78, false), dv.getUint32(os2Offset + 82, false)]
      : [0xffffffff, 0xffffffff];
  return { panose, unicodeBitfield, codepageBitfield };
}

export function encodeFaceVariantWord(weight: number, italic: boolean): number {
  return (((weight & 0xffff) << 16) | (5 << 8) | (italic ? 2 : 0)) >>> 0;
}

export interface BuildFontRegistryOptions {
  fontsDir?: string | null;
  fallbackFontPath?: string | null;
  offlineFixtureDir?: string | null;
  embeddedFonts?: EmbeddedFontRecord[];
}

export function buildFontRegistry(options: BuildFontRegistryOptions): FontRegistry {
  const sourcesByGuid = new Map<string, string | Uint8Array>();
  const bytesCache = new Map<string, Uint8Array>();
  const os2Cache = new Map<string, TtfOs2Metadata>();
  const familyMap = new Map<string, FontCatalogFaceRecord[]>();

  const loadFontBytes = (guid: string): Uint8Array | null => {
    const cached = bytesCache.get(guid);
    if (cached) return cached;
    const src = sourcesByGuid.get(guid);
    if (!src) return null;
    if (src instanceof Uint8Array) {
      bytesCache.set(guid, src);
      return src;
    }
    if (!fs.existsSync(src)) return null;
    const loaded = fs.readFileSync(src);
    bytesCache.set(guid, loaded);
    return loaded;
  };

  const getOs2ForGuid = (guid: string): TtfOs2Metadata => {
    let m = os2Cache.get(guid);
    if (!m) {
      const b = loadFontBytes(guid);
      m = b ? parseTtfOs2Metadata(b) : parseTtfOs2Metadata(new Uint8Array(0));
      os2Cache.set(guid, m);
    }
    return m;
  };

  const registerVariant = (
    family: string,
    guid: string,
    source: string | Uint8Array,
    weight = 400,
    italic = false,
    prepend = false,
  ): void => {
    sourcesByGuid.set(guid, source);
    if (source instanceof Uint8Array) {
      bytesCache.set(guid, source);
    }
    const meta = getOs2ForGuid(guid);
    const variantWord = encodeFaceVariantWord(weight, italic);
    const faceLabel = weight >= 700 ? (italic ? 'Bold Italic' : 'Bold') : italic ? 'Italic' : 'Regular';
    const record: FontCatalogFaceRecord = {
      variantWord,
      guid,
      fullName: `${family} ${faceLabel}`.trim(),
      unicodeBitfield: meta.unicodeBitfield,
      codepageBitfield: meta.codepageBitfield,
      panose: meta.panose,
    };

    const addUnderFamily = (famName: string): void => {
      let arr = familyMap.get(famName);
      if (!arr) {
        arr = [];
        familyMap.set(famName, arr);
      }
      if (!arr.some((x) => x.guid === guid && x.variantWord === variantWord)) {
        if (prepend) arr.unshift(record);
        else arr.push(record);
      }
    };

    addUnderFamily(family);
    for (const alias of FONT_FAMILY_ALIASES[family] ?? []) {
      addUnderFamily(alias);
    }
  };

  // 1. 优先注册文档内嵌 SFNT 字体（确保与原文档作者嵌入字面一致）。
  const embeddedList = options.embeddedFonts ?? [];
  for (let idx = 0; idx < embeddedList.length; idx++) {
    const emb = embeddedList[idx];
    if (!emb.dataBase64 || !emb.family) continue;
    const raw = Buffer.from(emb.dataBase64, 'base64');
    if (raw.byteLength < 16) continue;
    const guid = `embedded-${idx}-${emb.family}-${emb.weight}-${emb.italic ? 'i' : 'r'}.ttf`;
    registerVariant(emb.family, guid, new Uint8Array(raw.buffer, raw.byteOffset, raw.byteLength), emb.weight || 400, Boolean(emb.italic), true);
  }

  // 2. 扫描本地宿主/基准测试字体目录。
  const fontsDir = options.fontsDir;
  if (fontsDir && fs.existsSync(fontsDir)) {
    const manifestPath = path.join(fontsDir, 'fonts_manifest.json');
    if (fs.existsSync(manifestPath)) {
      const raw = JSON.parse(fs.readFileSync(manifestPath, 'utf8')) as
        | Array<Record<string, unknown>>
        | { fonts?: Array<Record<string, unknown>> };
      const list = Array.isArray(raw) ? raw : (raw.fonts ?? []);
      for (const item of list) {
        const rel = (item.file ?? item.path) as string | undefined;
        if (!rel) continue;
        const full = fs.existsSync(path.join(fontsDir, rel)) ? path.join(fontsDir, rel) : rel;
        if (!fs.existsSync(full)) continue;
        const guid = path.basename(full);
        const weight = Number(item.weight) || 400;
        const italic = Boolean(item.italic);
        const families =
          Array.isArray(item.families) && item.families.length > 0
            ? (item.families as string[])
            : [path.parse(guid).name.split('-')[0]];
        for (const fam of families) {
          registerVariant(fam, guid, full, weight, italic);
        }
      }
    } else {
      for (const name of fs.readdirSync(fontsDir)) {
        if (!/\.(ttf|otf|ttc)$/i.test(name)) continue;
        const full = path.join(fontsDir, name);
        const stem = path.parse(name).name;
        const fam = stem.split('-')[0];
        const weight = /-700\b|bold/i.test(stem) ? 700 : /-300\b|light/i.test(stem) ? 300 : 400;
        const italic = /italic/i.test(stem);
        registerVariant(fam, name, full, weight, italic);
      }
    }
  }

  // 3. 解析缺省兜底字体。
  let defaultPath: string | null =
    options.fallbackFontPath && fs.existsSync(options.fallbackFontPath) ? options.fallbackFontPath : null;
  if (!defaultPath) {
    const calibriSrc = sourcesByGuid.get('Calibri-400.ttf');
    const dejavu = options.offlineFixtureDir ? path.join(options.offlineFixtureDir, 'DejaVuSans.ttf') : null;
    if (typeof calibriSrc === 'string') {
      defaultPath = calibriSrc;
    } else if (dejavu && fs.existsSync(dejavu)) {
      defaultPath = dejavu;
    } else {
      for (const src of sourcesByGuid.values()) {
        if (typeof src === 'string') {
          defaultPath = src;
          break;
        }
      }
    }
  }

  let defaultGuid: string | null = null;
  if (defaultPath && fs.existsSync(defaultPath)) {
    defaultGuid = path.basename(defaultPath);
    if (!sourcesByGuid.has(defaultGuid)) {
      registerVariant(path.parse(defaultGuid).name.split('-')[0], defaultGuid, defaultPath, 400, false);
    }
  } else if (sourcesByGuid.size > 0) {
    defaultGuid = sourcesByGuid.keys().next().value ?? null;
  }

  if (!defaultGuid) {
    throw new Error('未找到可用默认 TTF 字体，请传入 --fonts-dir 或 --fallback-font');
  }

  const catalogEntries: FontCatalogFamilyEntry[] = [];
  for (const [familyName, faces] of familyMap.entries()) {
    catalogEntries.push({ familyName, faces });
  }

  return {
    sourcesByGuid,
    defaultGuid,
    catalogEntries,
    loadFontBytes,
  };
}

/**
 * 编码 `main.js` `MIc` 字体目录结构，供 `line-core.wasm` `fontCatalogDownloaded` 使用。
 */
export function encodeFontCatalog(entries: readonly FontCatalogFamilyEntry[]): Uint8Array {
  const w = new BinaryWriter(8192);
  w.u32(entries.length);
  for (const entry of entries) {
    w.utf16(entry.familyName);
    w.u32(entry.faces.length);
    for (const face of entry.faces) {
      w.u32(face.variantWord);
      w.utf16(face.guid);
      w.utf16(face.fullName);
      w.u32(face.unicodeBitfield.length);
      for (const u of face.unicodeBitfield) w.u32(u);
      w.u32(face.codepageBitfield.length);
      for (const c of face.codepageBitfield) w.u32(c);
      w.u32(face.panose.length);
      for (const b of face.panose) w.u8(b);
    }
  }
  return w.bytes();
}
