/**
 * PowerPoint Web Wasm (`textlayout_opt.wasm` + DirectWrite `dwrite10`) 离线字体管理与家族映射器。
 *
 * 职责：
 * 1. 加载文档内嵌字体 (`p:embeddedFont`) 与宿主本地字体文件 (`.ttf`/`.otf`/`.ttc`)。
 * 2. 针对平台缺失的 Office 专有字体与中文字体，映射至系统已有同类别字族或回退字库，
 *    避免过多无效大字体塞满 Wasm 堆内存，并确保中/英/符号零 `.notdef` 缺字。
 */

import fs from 'node:fs';
import path from 'node:path';
import type { PptEmbeddedFontRecord } from './model-schema.ts';

export interface FontAssetBuffer {
  label: string;
  bytes: Uint8Array;
}

export interface FontResolutionConfig {
  buffers: FontAssetBuffer[];
  defaultFallbackFonts: string;
  resolveFamily(requested: string | undefined, isEastAsia?: boolean): string;
}

const FONT_ALIAS_CANDIDATES: Readonly<Record<string, readonly string[]>> = {
  // 西文无衬线（Calibri / Aptos / Segoe UI -> Arial / Helvetica）
  Calibri: ['Calibri', 'Carlito', 'Arial', 'Helvetica'],
  'Calibri Light': ['Calibri Light', 'Calibri', 'Arial'],
  Aptos: ['Aptos', 'Calibri', 'Arial'],
  'Aptos Display': ['Aptos Display', 'Arial'],
  'Aptos Narrow': ['Aptos Narrow', 'Arial Narrow', 'Arial'],
  'Segoe UI': ['Segoe UI', 'Arial'],
  Tahoma: ['Tahoma', 'Arial'],
  'Trebuchet MS': ['Trebuchet MS', 'Arial'],
  Helvetica: ['Arial', 'Helvetica'],
  'Helvetica Neue': ['Arial', 'Helvetica Neue'],
  Corbel: ['Corbel', 'Arial'],
  Candara: ['Candara', 'Arial'],
  // 西文衬线
  Cambria: ['Cambria', 'Times New Roman', 'Georgia'],
  'Times New Roman': ['Times New Roman', 'Georgia'],
  Georgia: ['Georgia', 'Times New Roman'],
  Garamond: ['Georgia', 'Times New Roman'],
  // 等宽
  Consolas: ['Consolas', 'Courier New', 'Arial'],
  'Courier New': ['Courier New', 'Arial'],
  // 东亚黑体/圆体/等线
  'Microsoft YaHei': ['Microsoft YaHei', 'Heiti SC', 'Arial Unicode MS'],
  微软雅黑: ['Microsoft YaHei', 'Heiti SC', 'Arial Unicode MS'],
  'Microsoft YaHei UI': ['Microsoft YaHei', 'Heiti SC', 'Arial Unicode MS'],
  DengXian: ['DengXian', 'Heiti SC', 'Arial Unicode MS'],
  等线: ['DengXian', 'Heiti SC', 'Arial Unicode MS'],
  'DengXian Light': ['DengXian Light', 'Heiti SC', 'Arial Unicode MS'],
  'PingFang SC': ['PingFang SC', 'Heiti SC', 'Arial Unicode MS'],
  苹方: ['PingFang SC', 'Heiti SC', 'Arial Unicode MS'],
  '苹方-简': ['PingFang SC', 'Heiti SC', 'Arial Unicode MS'],
  SimHei: ['SimHei', 'Heiti SC', 'Arial Unicode MS'],
  黑体: ['SimHei', 'Heiti SC', 'Arial Unicode MS'],
  STHeiti: ['Heiti SC', 'Arial Unicode MS'],
  华文黑体: ['Heiti SC', 'Arial Unicode MS'],
  'Microsoft JhengHei': ['Heiti TC', 'Heiti SC', 'Arial Unicode MS'],
  微軟正黑體: ['Heiti TC', 'Heiti SC', 'Arial Unicode MS'],
  // 东亚宋体/明体/楷体/仿宋
  SimSun: ['SimSun', 'Songti SC', 'STSong', 'Arial Unicode MS'],
  宋体: ['SimSun', 'Songti SC', 'STSong', 'Arial Unicode MS'],
  NSimSun: ['NSimSun', 'Songti SC', 'STSong', 'Arial Unicode MS'],
  新宋体: ['NSimSun', 'Songti SC', 'STSong', 'Arial Unicode MS'],
  STSong: ['STSong', 'Songti SC', 'Arial Unicode MS'],
  华文宋体: ['STSong', 'Songti SC', 'Arial Unicode MS'],
  PMingLiU: ['Songti TC', 'Songti SC', 'Arial Unicode MS'],
  KaiTi: ['Kaiti SC', 'STKaiti', 'Songti SC', 'Arial Unicode MS'],
  楷体: ['Kaiti SC', 'STKaiti', 'Songti SC', 'Arial Unicode MS'],
  FangSong: ['STFangsong', 'Songti SC', 'Arial Unicode MS'],
  仿宋: ['STFangsong', 'Songti SC', 'Arial Unicode MS'],
  // 符号字体（映射至带完整 Unicode 符号集的字体或本地 Symbol/Wingdings）
  Wingdings: ['Wingdings', 'Arial Unicode MS'],
  Webdings: ['Webdings', 'Arial Unicode MS'],
  Symbol: ['Symbol', 'Arial Unicode MS'],
};

const FAMILY_TO_FILE_CANDIDATES: Readonly<Record<string, readonly string[]>> = {
  Arial: [
    '/System/Library/Fonts/Supplemental/Arial.ttf',
    '/System/Library/Fonts/Supplemental/Arial Bold.ttf',
    '/System/Library/Fonts/Supplemental/Arial Italic.ttf',
    '/System/Library/Fonts/Supplemental/Arial Bold Italic.ttf',
  ],
  'Arial Narrow': [
    '/System/Library/Fonts/Supplemental/Arial Narrow.ttf',
    '/System/Library/Fonts/Supplemental/Arial Narrow Bold.ttf',
  ],
  'Arial Black': ['/System/Library/Fonts/Supplemental/Arial Black.ttf'],
  'Times New Roman': [
    '/System/Library/Fonts/Supplemental/Times New Roman.ttf',
    '/System/Library/Fonts/Supplemental/Times New Roman Bold.ttf',
    '/System/Library/Fonts/Supplemental/Times New Roman Italic.ttf',
    '/System/Library/Fonts/Supplemental/Times New Roman Bold Italic.ttf',
  ],
  Georgia: [
    '/System/Library/Fonts/Supplemental/Georgia.ttf',
    '/System/Library/Fonts/Supplemental/Georgia Bold.ttf',
    '/System/Library/Fonts/Supplemental/Georgia Italic.ttf',
  ],
  Verdana: [
    '/System/Library/Fonts/Supplemental/Verdana.ttf',
    '/System/Library/Fonts/Supplemental/Verdana Bold.ttf',
  ],
  'Courier New': [
    '/System/Library/Fonts/Supplemental/Courier New.ttf',
    '/System/Library/Fonts/Supplemental/Courier New Bold.ttf',
  ],
  Wingdings: ['/System/Library/Fonts/Supplemental/Wingdings.ttf'],
  Webdings: ['/System/Library/Fonts/Supplemental/Webdings.ttf'],
  Symbol: ['/System/Library/Fonts/Symbol.ttf'],
  'Heiti SC': ['/System/Library/Fonts/STHeiti Light.ttc'],
  'Heiti TC': ['/System/Library/Fonts/STHeiti Light.ttc'],
  'Songti SC': ['/System/Library/Fonts/Supplemental/Songti.ttc'],
  'Songti TC': ['/System/Library/Fonts/Supplemental/Songti.ttc'],
  STSong: ['/System/Library/Fonts/Supplemental/Songti.ttc'],
  'Arial Unicode MS': ['/System/Library/Fonts/Supplemental/Arial Unicode.ttf'],
};

function normalizeFamilyKey(name: string): string {
  return name.trim().replace(/^[+]/, '');
}

function scanCustomFontDir(fontsDir: string): Map<string, string[]> {
  const byFamily = new Map<string, string[]>();
  if (!fs.existsSync(fontsDir)) return byFamily;
  for (const entry of fs.readdirSync(fontsDir, { withFileTypes: true })) {
    if (!entry.isFile()) continue;
    const ext = path.extname(entry.name).toLowerCase();
    if (ext !== '.ttf' && ext !== '.otf' && ext !== '.ttc') continue;
    const base = path.basename(entry.name, ext)
      .replace(/-(Regular|BoldItalic|Bold|Italic)$/i, '')
      .replace(/\s+(Regular|Bold\s*Italic|Bold|Italic)$/i, '')
      .trim();
    const list = byFamily.get(base) ?? [];
    list.push(path.join(fontsDir, entry.name));
    byFamily.set(base, list);
  }
  return byFamily;
}

export function prepareFontAssets(options: {
  requestedFonts: readonly string[];
  embeddedFonts: readonly PptEmbeddedFontRecord[];
  fontsDir?: string;
  defaultFontFamily?: string;
}): FontResolutionConfig {
  const buffers: FontAssetBuffer[] = [];
  const loadedPaths = new Set<string>();
  const loadedFamilies = new Set<string>();
  const customMap = options.fontsDir ? scanCustomFontDir(options.fontsDir) : new Map<string, string[]>();

  const loadFile = (filePath: string, familyHint: string): boolean => {
    if (!fs.existsSync(filePath)) return false;
    if (!loadedPaths.has(filePath)) {
      loadedPaths.add(filePath);
      buffers.push({ label: path.basename(filePath), bytes: new Uint8Array(fs.readFileSync(filePath)) });
    }
    loadedFamilies.add(familyHint);
    return true;
  };

  // 1. 加载文档内嵌字体（来自 OOXML p:embeddedFont 解混淆 SFNT 或 TTC）
  for (const emb of options.embeddedFonts) {
    if (!emb.base64) continue;
    const bytes = new Uint8Array(Buffer.from(emb.base64, 'base64'));
    if (bytes.byteLength > 0) {
      buffers.push({ label: `embedded:${emb.family}:${emb.style}`, bytes });
      loadedFamilies.add(normalizeFamilyKey(emb.family));
    }
  }

  // 2. 基础西文与全字符集回退字体（Arial + Arial Unicode MS + Heiti SC）
  for (const baseFam of ['Arial', 'Heiti SC', 'Arial Unicode MS']) {
    for (const p of FAMILY_TO_FILE_CANDIDATES[baseFam] ?? []) {
      loadFile(p, baseFam);
    }
  }
  const hasCjkFallback = loadedFamilies.has('Arial Unicode MS') || loadedFamilies.has('Heiti SC');

  // 3. 按需加载文档声明字体及对应别名字体（避免无关大 TTC 挤占内存）
  for (const rawName of options.requestedFonts) {
    const clean = normalizeFamilyKey(rawName);
    if (!clean) continue;
    if (customMap.has(clean)) {
      for (const p of customMap.get(clean)!) loadFile(p, clean);
      continue;
    }
    const candidates = FONT_ALIAS_CANDIDATES[clean] ?? [clean];
    for (const cand of candidates) {
      if (customMap.has(cand)) {
        for (const p of customMap.get(cand)!) loadFile(p, cand);
        break;
      }
      if (FAMILY_TO_FILE_CANDIDATES[cand]) {
        let anyLoaded = false;
        for (const p of FAMILY_TO_FILE_CANDIDATES[cand]) {
          if (loadFile(p, cand)) anyLoaded = true;
        }
        if (anyLoaded) break;
      }
    }
  }

  // 保底 Word 引擎自带的 DejaVuSans / Linux Liberation 回退
  if (!loadedFamilies.has('Arial')) {
    const linuxArialEquiv = [
      '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
      '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
    ];
    for (const p of linuxArialEquiv) {
      if (loadFile(p, 'DejaVu Sans')) break;
    }
  }

  const fallbackLatin = loadedFamilies.has('Arial')
    ? 'Arial'
    : (loadedFamilies.values().next().value ?? 'Arial');
  const fallbackCjk = loadedFamilies.has('Heiti SC')
    ? 'Heiti SC'
    : loadedFamilies.has('Arial Unicode MS')
      ? 'Arial Unicode MS'
      : fallbackLatin;

  const resolveFamily = (requested: string | undefined, isEastAsia = false): string => {
    const clean = requested ? normalizeFamilyKey(requested) : '';
    if (!clean || clean === 'default' || clean.startsWith('+')) {
      return isEastAsia ? fallbackCjk : fallbackLatin;
    }
    if (loadedFamilies.has(clean)) return clean;
    const candidates = FONT_ALIAS_CANDIDATES[clean];
    if (candidates) {
      for (const cand of candidates) {
        if (loadedFamilies.has(cand)) return cand;
      }
    }
    if (/[\u4e00-\u9fff\u3040-\u30ff]/.test(clean) || isEastAsia) {
      return fallbackCjk;
    }
    return hasCjkFallback && clean.toLowerCase().includes('hei')
      ? fallbackCjk
      : loadedFamilies.has('Arial Unicode MS') && /wingdings|webdings|symbol/i.test(clean)
        ? 'Arial Unicode MS'
        : fallbackLatin;
  };

  const defaultList = [
    loadedFamilies.has('Arial Unicode MS') ? 'Arial Unicode MS' : '',
    loadedFamilies.has('Heiti SC') ? 'Heiti SC' : '',
    fallbackLatin,
  ].filter(Boolean);

  return {
    buffers,
    defaultFallbackFonts: defaultList.join(','),
    resolveFamily,
  };
}
