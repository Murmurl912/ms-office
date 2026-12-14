/**
 * PowerPoint Web 离线文档模型契约与 ShapeTextProjection（CP 扁平化及段落区间映射）。
 *
 * 与 `export_pptx_model.dart` 输出的 `ppt-web-layout-model/1` 结构保持严格一致，
 * 并实现 Codex `shape-text.cjs` 中的段落-字符双层 CP 投影与增量文本替换语义。
 */

import type { CustomGeometryModel } from './preset-geometries.ts';

export interface SlideSizeModel {
  widthPt: number;
  heightPt: number;
  widthEmu: number;
  heightEmu: number;
  widthPx: number;
  heightPx: number;
}

export interface Transform2DModel {
  xPt: number;
  yPt: number;
  widthPt: number;
  heightPt: number;
  xEmu: number;
  yEmu: number;
  widthEmu: number;
  heightEmu: number;
  flipX: boolean;
  flipY: boolean;
  rotDeg: number;
  rot60k: number;
  /** 残余仿射矩阵 [a, b, c, d, tx, ty]（pt 空间，单位矩形局部坐标 -> 幻灯片坐标） */
  matrixPt: readonly [number, number, number, number, number, number];
}

export interface GradientStopModel {
  offset: number;
  colorArgb: number;
}

export type FillModel =
  | { kind: 'solid'; colorArgb: number }
  | { kind: 'linear'; angleDeg: number; stops: readonly GradientStopModel[] }
  | { kind: 'radial'; angleDeg?: number; stops: readonly GradientStopModel[] }
  | { kind: 'pattern'; preset: string; foregroundArgb: number; backgroundArgb: number }
  | {
      kind: 'picture';
      resourceKey?: string;
      opacity?: number;
      crop?: { left: number; top: number; right: number; bottom: number };
      tile?: { offsetXPt: number; offsetYPt: number; scaleX: number; scaleY: number } | null;
    };

export interface ArrowEndModel {
  kind: 'triangle' | 'stealth' | 'open' | 'arrow' | 'diamond' | 'oval' | string;
  width: 'small' | 'medium' | 'large';
  length: 'small' | 'medium' | 'large';
}

export interface StrokeModel {
  colorArgb: number;
  widthPt: number;
  widthEmu: number;
  cap: 'flat' | 'round' | 'square';
  join: 'miter' | 'round' | 'bevel';
  dash?: string;
  startArrow?: ArrowEndModel;
  endArrow?: ArrowEndModel;
}

export interface ShadowModel {
  colorArgb: number;
  blurRadiusPt: number;
  distancePt: number;
  angleDeg: number;
}

export interface ShapeStyleModel {
  fill?: FillModel | null;
  stroke?: StrokeModel | null;
  shadow?: ShadowModel | null;
}

export interface ResolvedPathCmdModel {
  kind: 'moveTo' | 'lineTo' | 'arcTo' | 'quadTo' | 'cubicTo' | 'close';
  x?: number;
  y?: number;
  cx?: number;
  cy?: number;
  c1x?: number;
  c1y?: number;
  c2x?: number;
  c2y?: number;
  wR?: number;
  hR?: number;
  stAng?: number;
  swAng?: number;
}

export interface ResolvedPathModel {
  width: number;
  height: number;
  fillMode: 'none' | 'normal' | 'norm' | 'darken' | 'darkenLess' | 'lighten' | 'lightenLess';
  stroke: boolean;
  fillRule: 'nonzero' | 'evenodd';
  commands: readonly ResolvedPathCmdModel[];
}

export interface ShapeGeometryModel {
  preset?: string;
  isCustom: boolean;
  adjustments?: Readonly<Record<string, number>>;
  customGeometry?: CustomGeometryModel;
  resolvedPaths?: readonly ResolvedPathModel[];
}

export interface RunStyleModel {
  latinFont: string;
  eastAsiaFont?: string;
  fontSizePt: number;
  szCentipts: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
  baselinePct: number;
  charSpacingCentipts: number;
  cap: 'none' | 'allCaps' | 'smallCaps';
  language?: string;
  rtl: boolean;
  colorArgb: number;
  highlightArgb?: number;
}

export type TextSpacingModel =
  | { kind: 'percent'; value100k: number }
  | { kind: 'point'; centipts: number };

export interface BulletModel {
  kind: 'none' | 'char' | 'autoNum';
  char?: string;
  scheme?: string;
  schemeId?: number;
  startAt?: number;
  colorFollowText?: boolean;
  colorArgb?: number;
  sizeFollowText?: boolean;
  sizePct100k?: number;
  sizeCentipts?: number;
  fontFollowText?: boolean;
  font?: string;
}

export interface ParagraphStyleModel {
  level: number;
  alignment: 'left' | 'center' | 'right' | 'justify' | 'justifyLow' | 'distributed' | 'thaiDistributed';
  marginLeftEmu: number;
  marginRightEmu: number;
  indentEmu: number;
  defaultTabSizeEmu: number;
  rtl: boolean;
  eaLnBrk: boolean;
  latinLnBrk: boolean;
  hangingPunct: boolean;
  fontAlignment: 'automatic' | 'top' | 'center' | 'baseline' | 'bottom';
  lineSpacing?: TextSpacingModel;
  spaceBefore?: TextSpacingModel;
  spaceAfter?: TextSpacingModel;
  tabStops?: readonly { posEmu: number; alignment: 'left' | 'center' | 'right' | 'decimal' }[];
  bullet?: BulletModel;
  defRPr: RunStyleModel;
}

export interface TextRunModel {
  kind: 'run' | 'field' | 'break' | 'tab';
  id?: string;
  fieldType?: string;
  text: string;
  rPr: RunStyleModel;
}

export interface ParagraphModel {
  pPr: ParagraphStyleModel;
  runs: TextRunModel[];
  endParaRPr: RunStyleModel;
}

export interface TextBoxStyleModel {
  lInsEmu: number;
  tInsEmu: number;
  rInsEmu: number;
  bInsEmu: number;
  anchor: 'top' | 'middle' | 'bottom';
  centerAnchor: boolean;
  direction: string;
  autoFit: 'none' | 'normal' | 'shape';
  fontScale: number;
  lineSpacingReduction: number;
  defaultLineSpacing: 'natural' | 'powerPoint' | 'drawingMlCompatible';
  wrapText: boolean;
  horizontalOverflow: 'overflow' | 'clip';
  verticalOverflow: 'overflow' | 'ellipsis' | 'clip';
  useParagraphSpacing: boolean;
  rotationDeg: number;
  upright: boolean;
  columnCount?: number;
  columnSpacingEmu?: number;
  rtlColumns?: boolean;
}

export interface TextBodyModel {
  paragraphs: ParagraphModel[];
}

export interface AutoShapeNodeModel {
  kind: 'shape';
  id: string;
  sourceId: string;
  name?: string;
  smartArtModelId?: string;
  useBackgroundFill?: boolean;
  isSmartArtChild?: boolean;
  transform: Transform2DModel;
  geometry: ShapeGeometryModel;
  style: ShapeStyleModel;
  compensateTextFlipH: boolean;
  textTransform?: readonly [number, number, number, number, number, number];
  textBoxStyle?: TextBoxStyleModel;
  textBody?: TextBodyModel;
}

export interface ConnectorNodeModel {
  kind: 'connector';
  id: string;
  sourceId: string;
  name?: string;
  transform: Transform2DModel;
  geometry: ShapeGeometryModel;
  style: { stroke?: StrokeModel | null };
}

export interface PictureNodeModel {
  kind: 'picture';
  id: string;
  sourceId: string;
  name?: string;
  transform: Transform2DModel;
  resourceKey?: string;
  resourceId: string;
  crop: { left: number; top: number; right: number; bottom: number };
  fillRect?: { left: number; top: number; right: number; bottom: number };
  opacity: number;
  geometry: ShapeGeometryModel;
  style: ShapeStyleModel;
}

export interface GroupNodeModel {
  kind: 'group' | 'smartArt';
  id: string;
  sourceId: string;
  layerId?: string;
  children: SlideElementModel[];
}

export interface TableCellModel {
  rowIndex: number;
  colIndex: number;
  rowSpan: number;
  colSpan: number;
  hMerge: boolean;
  vMerge: boolean;
  marginsEmu: { left: number; top: number; right: number; bottom: number };
  verticalAnchor: 'top' | 'middle' | 'bottom';
  direction: string;
  fill?: FillModel | null;
  borders: {
    top?: StrokeModel | null;
    bottom?: StrokeModel | null;
    left?: StrokeModel | null;
    right?: StrokeModel | null;
    diagDown?: StrokeModel | null;
    diagUp?: StrokeModel | null;
  };
  textBoxStyle: TextBoxStyleModel;
  textBody?: TextBodyModel;
}

export interface TableNodeModel {
  kind: 'table';
  id: string;
  sourceId: string;
  transform: Transform2DModel;
  tableWidthEmu: number;
  tableHeightEmu: number;
  rightToLeft: boolean;
  backgroundFill?: FillModel | null;
  columns: readonly number[];
  rows: readonly { index: number; heightEmu: number; cells: readonly TableCellModel[] }[];
}

export interface ChartSceneFormat {
  fill?:
    | { color: string }
    | { shade: { angle?: number; center?: { x: number; y: number } }; stops: readonly { pos: number; color: string }[] }
    | { pattern: number; foregroundColor: string; backgroundColor: string };
  line?: {
    fill?: ChartSceneFormat['fill'];
    thickness?: number;
    dashType?: number;
    dashStyle?: string;
    dashPatternPx?: readonly number[];
    capType?: number;
    joinType?: number;
    headEnd?: { type: number; width: number; length: number };
    tailEnd?: { type: number; width: number; length: number };
  };
  text?: {
    fill?: { color: string };
    weight?: number;
    style?: number;
    faceName?: string;
    pixelSize?: number;
  };
  clipRectIndex?: number;
}

export interface ChartSceneElement {
  id?: string;
  format?: ChartSceneFormat;
  geometry?: readonly {
    op: number;
    format?: ChartSceneFormat;
    fillMode?: number;
    startPoint?: { x: number; y: number };
    filled?: boolean;
    closed?: boolean;
    points?: readonly { x: number; y: number }[];
    escape?: number;
    data?: unknown;
  }[];
  text?: {
    location: { x: number; y: number };
    angle: number;
    size: { width: number; height: number };
    text: string;
    lines: readonly {
      height: number;
      isTrimmed: boolean;
      runs: readonly {
        start: number;
        length: number;
        baseline: number;
        format?: ChartSceneFormat['text'];
      }[];
    }[];
  };
  children?: readonly ChartSceneElement[];
}

export interface ChartSceneGraph {
  size: { width: number; height: number };
  borderWidth?: number;
  clipRects?: readonly { left: number; top: number; right: number; bottom: number }[];
  root: ChartSceneElement;
}

export interface ChartNodeModel {
  kind: 'chart';
  id: string;
  sourceId: string;
  chartId: string;
  transform: Transform2DModel;
  sceneGraph?: ChartSceneGraph;
  interactivity?: { plotCount: number; plotKinds: readonly string[] };
}

export type SlideElementModel =
  | AutoShapeNodeModel
  | ConnectorNodeModel
  | PictureNodeModel
  | GroupNodeModel
  | TableNodeModel
  | ChartNodeModel;

export interface SlideModel {
  slideId: string;
  index: number;
  slideNumber: number;
  background: FillModel;
  shapes: SlideElementModel[];
}

export interface PptEmbeddedFontRecord {
  family: string;
  style: string;
  byteLength: number;
  base64: string;
}

export interface ResourceEntryModel {
  mimeType: string;
  byteLength: number;
  dataUri: string;
}

export interface PptWebDocumentModel {
  schema: 'ppt-web-layout-model/1';
  meta: {
    sourcePath: string;
    format: 'pptx' | 'ppt';
    sdkParseUs: number;
    modelExportUs: number;
    firstSlideNumber: number;
    requestedFonts: readonly string[];
  };
  slideSize: SlideSizeModel;
  embeddedFonts: readonly PptEmbeddedFontRecord[];
  resources: Readonly<Record<string, ResourceEntryModel>>;
  slides: SlideModel[];
}

// ---------------------------------------------------------------------------
// ShapeTextProjection（对齐 `shape-text.cjs` 中的两级 CP 投影）
// ---------------------------------------------------------------------------

export interface ParagraphCpMapping {
  paragraphIndex: number;
  shapeCpStart: number;
  textLength: number;
  separatorLength: number;
}

export interface ShapeTextProjection {
  textInternal: string;
  paragraphs: ParagraphCpMapping[];
}

export function projectShapeText(body: TextBodyModel): ShapeTextProjection {
  const parts: string[] = [];
  const paragraphs: ParagraphCpMapping[] = [];
  let cursor = 0;

  for (let i = 0; i < body.paragraphs.length; i++) {
    const para = body.paragraphs[i];
    const paraText = para.runs.map((r) => r.text).join('');
    const sepLen = i + 1 < body.paragraphs.length ? 1 : 0;
    paragraphs.push({
      paragraphIndex: i,
      shapeCpStart: cursor,
      textLength: paraText.length,
      separatorLength: sepLen,
    });
    parts.push(paraText);
    if (sepLen > 0) parts.push('\n');
    cursor += paraText.length + sepLen;
  }

  return { textInternal: parts.join(''), paragraphs };
}

export function mapShapeCpToParagraph(
  projection: ShapeTextProjection,
  shapeCp: number,
): { paragraphIndex: number; paragraphCp: number } {
  const mappings = projection.paragraphs;
  if (mappings.length === 0) return { paragraphIndex: 0, paragraphCp: 0 };
  const clamped = Math.max(0, Math.min(shapeCp, projection.textInternal.length));
  for (const m of mappings) {
    if (clamped <= m.shapeCpStart + m.textLength) {
      return {
        paragraphIndex: m.paragraphIndex,
        paragraphCp: Math.max(0, clamped - m.shapeCpStart),
      };
    }
  }
  const last = mappings[mappings.length - 1];
  return { paragraphIndex: last.paragraphIndex, paragraphCp: last.textLength };
}

/**
 * 仅修改受影响段落 `paragraphIndex` 的 [start, lim) 文本并生成隔离更新后的 TextBodyModel，
 * 复现 PowerPoint Web 中 `TextRange` 局部替换与单形状失效范围。
 */
export function replaceParagraphTextRange(
  body: TextBodyModel,
  paragraphIndex: number,
  startCp: number,
  endCp: number,
  replacement: string,
): TextBodyModel {
  const nextParagraphs = body.paragraphs.map((p, idx) => {
    if (idx !== paragraphIndex) return p;
    const flatText = p.runs.map((r) => r.text).join('');
    const s = Math.max(0, Math.min(startCp, flatText.length));
    const e = Math.max(s, Math.min(endCp, flatText.length));
    if (p.runs.length === 0) {
      return {
        ...p,
        runs: [{ kind: 'run' as const, text: replacement, rPr: { ...p.endParaRPr } }],
      };
    }
    const newRuns: TextRunModel[] = [];
    let pos = 0;
    let inserted = false;
    for (const run of p.runs) {
      const rStart = pos;
      const rEnd = pos + run.text.length;
      pos = rEnd;
      if (rEnd <= s || rStart >= e) {
        newRuns.push(run);
        if (!inserted && rEnd === s && s === e) {
          newRuns.push({ kind: 'run', text: replacement, rPr: { ...run.rPr } });
          inserted = true;
        }
        continue;
      }
      const prefix = s > rStart ? run.text.slice(0, s - rStart) : '';
      const suffix = e < rEnd ? run.text.slice(e - rStart) : '';
      const mid = inserted ? '' : replacement;
      inserted = true;
      const combined = prefix + mid + suffix;
      if (combined.length > 0) {
        newRuns.push({ ...run, text: combined });
      }
    }
    if (!inserted) {
      const baseStyle = p.runs[p.runs.length - 1]?.rPr ?? p.endParaRPr;
      newRuns.push({ kind: 'run', text: replacement, rPr: { ...baseStyle } });
    }
    return { ...p, runs: newRuns };
  });
  return { paragraphs: nextParagraphs };
}
