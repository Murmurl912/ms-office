/**
 * Word Web 离线排版、断行、增量调度与矢量渲染引擎的强类型数据模型与放置盒树契约。
 *
 * 将逆向还原自 `main.js`、`wlad.js` 与 `box4.dll2.js` 的混淆属性（如 `se/nf/Qd`、`XTa`、`Nhi`、
 * `b8q`、`Pdc`、`MB`、`Nfb`、`q7`、`Kza`、`f5`、`u0`、`Ra`、`Lg`、`dwq`、`fkb`、`ADf`）
 * 统一映射为语义清晰的 TypeScript 接口，供 `WLAD Wasm` 执行器与 `JS Page` 执行器共享。
 */

export const LINE_UNITS_PER_INCH = 294912;
export const CSS_DPI = 96;
export const TWIPS_PER_INCH = 1440;
export const UNITS_PER_PX = LINE_UNITS_PER_INCH / CSS_DPI; // 3072
export const TWIPS_PER_PX = TWIPS_PER_INCH / CSS_DPI; // 15
export const GLYPH_PATH_EM_PX = 144;
export const INFINITE_HEIGHT_PX = 1e9;

/** 文档源树节点类型（对应 `export_docx_model.dart` 输出的 `kind`）。 */
export const ModelNodeKind = {
  DocumentRoot: 0,
  Section: 1,
  Paragraph: 2,
  Table: 4,
  TableRow: 5,
  TableCell: 6,
  Header: 8,
  Footer: 9,
  FloatingGraphic: 10,
  FootnoteStory: 13,
} as const;
export type ModelNodeKind = (typeof ModelNodeKind)[keyof typeof ModelNodeKind];

/** 排版放置盒类型（对应 Word Web `Box.kind` / `Task.EPa` 0..13）。 */
export const PlacedBoxKind = {
  Page: 0,
  Section: 1,
  Track: 2,
  Paragraph: 3,
  ClientElement: 4,
  Table: 5,
  TableRow: 6,
  TableCell: 7,
  Header: 8,
  Footer: 9,
  FloatingGraphic: 10,
  FootnoteContainer: 11,
  FootnoteColumn: 12,
  FootnoteItem: 13,
} as const;
export type PlacedBoxKind = (typeof PlacedBoxKind)[keyof typeof PlacedBoxKind];

/** 块/行退出原因（`0=自然折行或空间耗尽`, `1=手动分页 \f`, `2=手动分栏 \x0e`）。 */
export const BlockExitReason = {
  Normal: 0,
  ManualPageBreak: 1,
  ManualColumnBreak: 2,
} as const;
export type BlockExitReason = (typeof BlockExitReason)[keyof typeof BlockExitReason];

// ============================================================================
// 1. 输入文档模型 JSON Schema (`word-web-layout-model/2`, 向下兼容 `/1`)
// ============================================================================

export interface WordWebModelMeta {
  sourcePath: string;
  defaultTabTwips: number;
  defaultFontFamily: string;
  usedFontFamilies: string[];
  evenAndOddHeaders?: boolean;
  footnotePosition?: 0 | 1; // 0 = beneathText, 1 = pageBottom
  footnoteNumberFormat?: string;
  footnoteStartNumber?: number;
  footnoteRestartRule?: string;
  sdkParseUs?: number;
  modelExportUs?: number;
}

export interface EmbeddedFontRecord {
  family: string;
  weight: number;
  italic: boolean;
  byteLength: number;
  dataBase64: string;
}

export interface MediaResourceRecord {
  mimeType: string;
  byteLength: number;
  dataUri: string;
}

export interface VectorGradientStop {
  offset: number;
  colorArgb: number;
}

export type VectorFillSpec =
  | { kind: 'solid'; colorArgb: number }
  | { kind: 'linear' | 'radial'; angleDeg?: number; stops: VectorGradientStop[] }
  | { kind: 'picture'; resourceKey: string; opacity?: number };

export interface VectorStrokeSpec {
  colorArgb: number;
  widthPx: number;
  cap?: 'butt' | 'round' | 'square';
  join?: string;
  dashArrayPx?: number[];
}

export interface RectPx {
  x: number;
  y: number;
  width: number;
  height: number;
}

export type VectorSceneItem =
  | {
      kind: 'path';
      d: string;
      fillRule?: 'nonzero' | 'evenodd';
      opacity?: number;
      fill?: VectorFillSpec;
      stroke?: VectorStrokeSpec;
    }
  | {
      kind: 'picture';
      clipD?: string;
      boundsPx: RectPx;
      resourceKey: string;
      opacity?: number;
      stroke?: VectorStrokeSpec;
    }
  | {
      kind: 'textbox';
      boundsPx: RectPx;
      verticalAlign: 0 | 1 | 2; // 0 = top, 1 = bottom, 2 = middle
      clip: boolean;
      blocks: BlockNode[];
    }
  | {
      kind: 'label';
      xPx: number;
      yPx: number;
      text: string;
      fontFamily: string;
      fontSizePx: number;
      bold: boolean;
      italic: boolean;
      colorArgb: number;
      rotationDeg?: number;
    };

export interface VectorSceneSpec {
  widthPx: number;
  heightPx: number;
  items: VectorSceneItem[];
}

export interface InlineObjectRecord {
  imageId: number;
  kind: string;
  widthPx: number;
  heightPx: number;
  resourceKey?: string;
  label?: string;
  vectorScene?: VectorSceneSpec;
}

export interface ParagraphBorderEdgeSpec {
  style: 'single' | 'double' | 'dotted' | 'dashed';
  widthPx: number;
  spacePx: number;
  colorArgb: number;
}

export interface ParagraphBordersSpec {
  top?: ParagraphBorderEdgeSpec;
  bottom?: ParagraphBorderEdgeSpec;
  left?: ParagraphBorderEdgeSpec;
  right?: ParagraphBorderEdgeSpec;
  between?: ParagraphBorderEdgeSpec;
  bar?: ParagraphBorderEdgeSpec;
}

export interface TableBorderEdgeSpec {
  style: 'none' | 'single' | 'double' | 'thinThick' | 'thickThin' | 'dashed' | 'dotted';
  widthPx: number;
  thicknessPx: number;
  bandsPx: number[];
  colorArgb: number;
  weight: number;
  precedence: number;
}

export interface TableCellBordersSpec {
  top?: TableBorderEdgeSpec;
  bottom?: TableBorderEdgeSpec;
  left?: TableBorderEdgeSpec;
  right?: TableBorderEdgeSpec;
  insideH?: TableBorderEdgeSpec;
  outerTop?: TableBorderEdgeSpec;
  outerBottom?: TableBorderEdgeSpec;
  tl2br?: TableBorderEdgeSpec;
  tr2bl?: TableBorderEdgeSpec;
}

export interface RunStyleSpec {
  fontFamily: string;
  fontSizeHalfPt: number;
  bold: boolean;
  italic: boolean;
  kerning: boolean;
  underline: boolean;
  underlineStyle?: string;
  underlineColorArgb?: number;
  strikethrough: boolean;
  strikethroughStyle?: string;
  colorArgb: number;
  highlightArgb?: number;
  shadingArgb?: number;
  verticalAlign: number; // 0 = baseline, 1 = superscript, 2 = subscript
  isPageBreak: boolean;
  allCaps: boolean;
  smallCaps: boolean;
}

export type ParagraphRunSpec =
  | {
      kind: 0;
      text: string;
      style: RunStyleSpec;
    }
  | {
      kind: 1;
      imageId: number;
      widthEmu: number;
      heightEmu: number;
      style: RunStyleSpec;
    };

export interface TabStopSpec {
  positionTwips: number;
  alignment: number; // 0=left, 1=center, 2=right, 3=decimal, 4=bar
  leader: number; // 0=none, 1=dot, 2=hyphen, 3=underscore
}

export interface ParagraphFieldSpec {
  cp: number;
  cpLength?: number;
  runIndex?: number;
  /** 0 = PAGE, 1 = NUMPAGES, 2 = footnoteLink, 3 = footnoteRefMark, 4 = endnoteLink */
  type: number;
  footnoteId?: number;
  endnoteId?: number;
  customMark?: boolean;
  displayMark?: string;
}

export interface FloatingGraphicNode {
  id: number;
  kind: 10;
  cp: number;
  widthPx: number;
  heightPx: number;
  offsetXPx: number;
  offsetYPx: number;
  wrapKind: number; // 0 = none (in-front/behind), 1 = wrapped cutout
  wrapSide?: string;
  horizontalRef?: string;
  verticalRef?: string;
  behindText: boolean;
  resourceKey?: string;
  vectorScene?: VectorSceneSpec;
  label?: string;
}

export interface ParagraphReaderProps {
  spaceBeforePx: number;
  spaceAfterPx: number;
  spaceBeforeAuto: boolean;
  spaceAfterAuto: boolean;
  contextualSpacing: boolean;
  styleId: number;
  listId?: number;
  keepWithNext: boolean;
  keepTogether: boolean;
  widowControl: boolean;
  pageBreakBefore: boolean;
  suppressLineNumbers: boolean;
  isSeparatorLine?: boolean;
  shadingArgb?: number;
  borders?: ParagraphBordersSpec;
  borderTopWidthPx?: number;
  borderBottomWidthPx?: number;
  totalCpCount: number;
  fields: ParagraphFieldSpec[];
  floatingImages: FloatingGraphicNode[];
}

export interface ParagraphLineProps {
  indentLeftTwips: number;
  indentRightTwips: number;
  specialIndentType: number; // 0=none, 1=firstLine, 2=hanging
  specialIndentTwips: number;
  lineSpacingRule: number; // 0=multiple(240=1x), 1=atLeast(lineUnits), 2=exact(lineUnits)
  lineSpacingValue: number;
  alignment: number; // 0=left, 1=center, 2=right, 3=justify, 4=distribute
  isListParagraph: boolean;
  isRtl: number;
  listAlignment: number;
  defaultTabTwips: number;
  tabs: TabStopSpec[];
  runs: ParagraphRunSpec[];
  prefixRuns: ParagraphRunSpec[];
}

export interface ParagraphNode {
  id: number;
  kind: 2;
  sourceId: string;
  /** 段落文本增量修订版本号（供 `LineCoreEngine` 段落句柄失效重建使用）。 */
  revision?: number;
  readerProps: ParagraphReaderProps;
  lineProps: ParagraphLineProps;
}

export interface TableCellPaddingPx {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

export interface TableCellNode {
  id: number;
  kind: 6;
  sourceId: string;
  colSpan: number;
  rowSpan: number;
  isGhost: boolean;
  /** 0 = top, 1 = bottom, 2 = center（严格对应 Word Web `tUg` 枚举）。 */
  verticalAlign?: number;
  shadingArgb?: number;
  borders?: TableCellBordersSpec;
  paddingPx: TableCellPaddingPx;
  children: BlockNode[];
}

export interface TableRowNode {
  id: number;
  kind: 5;
  sourceId: string;
  isHeader: boolean;
  keepTogether: boolean;
  /** 0 = auto, 1 = atLeast, 2 = exact */
  heightRule?: number;
  preferredHeightPx: number | null;
  cells: TableCellNode[];
}

export interface TableNode {
  id: number;
  kind: 4;
  sourceId: string;
  alignment: number; // 0=left, 1=center, 2=right
  indentPx?: number;
  cellSpacingPx: number;
  shadingArgb?: number;
  columnWidthsPx: number[];
  rows: TableRowNode[];
}

export type BlockNode = ParagraphNode | TableNode;

export interface HeaderFooterNode {
  id: number;
  kind: 8 | 9;
  sourceId?: string;
  children: BlockNode[];
}

export interface FootnoteStoryNode {
  id: number;
  kind: 13;
  footnoteId?: number;
  endnoteId?: number;
  type: 'normal' | 'separator' | 'endnote';
  children: BlockNode[];
}

export interface SectionColumnsSpec {
  equalWidth: boolean;
  count: number;
  gapPx: number;
  custom: Array<{ widthPx: number; spacePx: number }>;
}

export interface SectionLineNumberingSpec {
  /** 0 = off, 1 = perPage, 2 = perSection, 3 = continuous */
  mode: number;
  start: number;
  countBy: number;
  distancePx: number;
}

export interface SectionFootnotePropsSpec {
  /** 0 = beneathText, 1 = pageBottom */
  position: number;
  numberFormat: string;
  startNumber: number;
  restartRule: string;
  columns: number;
}

export interface SectionNode {
  id: number;
  kind: 1;
  sourceId: string;
  /** 0 = continuous, 1 = even/odd, 2 = newPage */
  breakCode: number;
  pageWidthPx: number;
  pageHeightPx: number;
  bodyOriginXPx: number;
  bodyOriginYPx: number;
  bodyWidthPx: number;
  bodyHeightPx: number;
  headerDistancePx: number;
  footerDistancePx: number;
  differentFirstPage: boolean;
  evenAndOddHeaders?: boolean;
  isRtlColumns: boolean;
  pageNumberStart: number | null;
  pageNumberFormat: string;
  columns: SectionColumnsSpec;
  lineNumbering: SectionLineNumberingSpec;
  footnoteProps?: SectionFootnotePropsSpec;
  header: HeaderFooterNode | null;
  footer: HeaderFooterNode | null;
  headers?: {
    default?: HeaderFooterNode;
    first?: HeaderFooterNode;
    even?: HeaderFooterNode;
  };
  footers?: {
    default?: HeaderFooterNode;
    first?: HeaderFooterNode;
    even?: HeaderFooterNode;
  };
  children: BlockNode[];
}

export interface DocumentRootNode {
  id: number;
  kind: 0;
  sections: SectionNode[];
}

export type AnyModelNode =
  | DocumentRootNode
  | SectionNode
  | ParagraphNode
  | TableNode
  | TableRowNode
  | TableCellNode
  | HeaderFooterNode
  | FloatingGraphicNode
  | FootnoteStoryNode;

export interface WordWebDocumentModel {
  schema: string;
  meta: WordWebModelMeta;
  documentRootId: number;
  sections: SectionNode[];
  footnotes?: Record<string, FootnoteStoryNode>;
  footnoteSeparator?: FootnoteStoryNode;
  endnotes?: Record<string, FootnoteStoryNode>;
  embeddedFonts?: EmbeddedFontRecord[];
  inlineObjects: Record<string, InlineObjectRecord>;
  resources: Record<string, MediaResourceRecord>;
}

// ============================================================================
// 2. 共享几何、断点、域依赖与放置盒树 (`PlacedBox` Tree)
// ============================================================================

export interface Point2D {
  u: number; // X in CSS px
  v: number; // Y in CSS px
}

export interface Size2D {
  nf: number; // width in CSS px
  Qd: number; // height in CSS px
}

export interface EnterGeometry {
  columnWidth: number;
  availableHeight: number;
}

/** 盒子树内引用到的动态域类型汇总（对应 `ADf`：`qFc`、`i8b`、`qnj`、`Msj`）。 */
export interface FieldDependencyFlags {
  usesPageNumber: boolean;
  usesPageCount: boolean;
  usesFootnoteLink: boolean;
  usesFootnoteMark: boolean;
}

export const EMPTY_FIELD_FLAGS: FieldDependencyFlags = {
  usesPageNumber: false,
  usesPageCount: false,
  usesFootnoteLink: false,
  usesFootnoteMark: false,
};

export function mergeFieldFlags(a: FieldDependencyFlags, b: FieldDependencyFlags): FieldDependencyFlags {
  if (!b.usesPageNumber && !b.usesPageCount && !b.usesFootnoteLink && !b.usesFootnoteMark) return a;
  if (!a.usesPageNumber && !a.usesPageCount && !a.usesFootnoteLink && !a.usesFootnoteMark) return b;
  return {
    usesPageNumber: a.usesPageNumber || b.usesPageNumber,
    usesPageCount: a.usesPageCount || b.usesPageCount,
    usesFootnoteLink: a.usesFootnoteLink || b.usesFootnoteLink,
    usesFootnoteMark: a.usesFootnoteMark || b.usesFootnoteMark,
  };
}

/** 跨页/跨栏续排断点记录抽象契约（`WLAD` 原生断点与 `JS` 结构化断点均实现此契约）。 */
export interface PageBreakToken {
  readonly executorKind: 'wlad' | 'js';
  /** 最内层续接源节点（对应 `T8b`）。 */
  readonly innermostNode: AnyModelNode | null;
  /** 外层续接节或块节点（对应 `h5`）。 */
  readonly currentChild: AnyModelNode | null;
  /** 子节点内部断点（对应 `MO`；为 `null` 表示位于该子节点起始处）。 */
  readonly innerBreak: PageBreakToken | null;
  /** 续排逻辑页码（对应 `Rug`）。 */
  readonly nextPageNumber?: number;
  /** 续排行号计数（对应 `Hw`）。 */
  readonly nextLineNumber?: number;
  /** 续排脚注自动序号（对应 `Dhh`）。 */
  readonly nextFootnoteNumber?: number;
  equals(other: PageBreakToken | null): boolean;
  containsMissingOrHiddenNodes(tree: DocumentTreeIndex): boolean;
}

/** 父盒指向子盒的定位边（对应 `jTb`：`{ position: { u, v }, Vc: childBox }`）。 */
export interface BoxEdge<T extends PlacedBox = PlacedBox> {
  position: Point2D;
  box: T;
  spaceBeforePx?: number;
  spaceAfterPx?: number;
}

/** 单行排版度量与定位信息（对应 `Yck` / `formatLine` 输出）。 */
export interface PlacedLine {
  origin: Point2D;
  startCp: number;
  endCp: number;
  ascentPx: number;
  lineHeightPx: number;
  trailingTrimPx: number;
  isLastInPara: boolean;
  isManualBreak: boolean;
  /** 0 = pageBreak, 1 = columnBreak */
  manualBreakKind: number;
  leftCutPx: number;
  rightCutPx: number;
  lineNumber?: number;
}

/** 动态域在当前页上下文中的实际展开值上下文。 */
export interface PageDynamicFieldContext {
  pageNumber: number;
  pageNumberFormat: string;
  totalPages: number;
  /** `footnoteId -> 格式化后的脚注序号文本`（如 `"1"`、`"i"`）。 */
  footnoteMarks?: ReadonlyMap<number, string>;
  /** 当前若位于某条脚注故事内部，该脚注的格式化序号。 */
  activeFootnoteMark?: string;
}

export interface PlacedBoxBase {
  readonly boxId: string;
  readonly kind: PlacedBoxKind;
  readonly node: AnyModelNode;
  readonly size: Size2D;
  readonly enterBreak: PageBreakToken | null;
  readonly outgoingBreak: PageBreakToken | null;
  readonly exitReason: BlockExitReason;
  readonly fieldFlags: FieldDependencyFlags;
  /** 排版期间探查过但未放入本盒的依赖节点（如 `keepWithNext` 回滚块、隐藏节点、脚注备选方案）。 */
  readonly extraDependencies: AnyModelNode[];
  /** 缓存最小可复用可用高度（对应 `v5a`）。 */
  readonly minReusableHeightPx: number;
  /** 该盒或其子孙是否已因源节点编辑而标脏（对应 `fkb`）。 */
  isDirty: boolean;
}

export interface PlacedParagraphBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.Paragraph;
  readonly node: ParagraphNode;
  readonly startCp: number;
  readonly endCp: number;
  readonly isEndOfParagraph: boolean;
  readonly lines: PlacedLine[];
  readonly fieldContext: PageDynamicFieldContext;
}

export interface PlacedFloatingGraphicBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.FloatingGraphic;
  readonly node: FloatingGraphicNode;
}

export interface PlacedTableCellBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.TableCell;
  readonly node: TableCellNode;
  readonly isGhost: boolean;
  readonly rowSpanIndex: number;
  readonly children: BoxEdge[];
}

export interface PlacedTableRowBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.TableRow;
  readonly node: TableRowNode;
  readonly isRepeatedHeader: boolean;
  readonly isCarriedRow: boolean;
  readonly isLastFragmentOnPage?: boolean;
  readonly children: BoxEdge<PlacedTableCellBox>[];
}

export interface PlacedTableBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.Table;
  readonly node: TableNode;
  readonly children: BoxEdge<PlacedTableRowBox>[];
  readonly rawRowsForCache?: PlacedTableRowBox[];
}

export interface PlacedTrackBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.Track;
  readonly children: BoxEdge[];
}

export interface PlacedSectionBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.Section;
  readonly node: SectionNode;
  readonly balanced: boolean;
  readonly children: BoxEdge<PlacedTrackBox>[];
}

export interface PlacedHeaderFooterBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.Header | typeof PlacedBoxKind.Footer;
  readonly node: HeaderFooterNode;
  readonly children: BoxEdge[];
  readonly fieldContext: PageDynamicFieldContext;
}

export interface PlacedFootnoteItemBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.FootnoteItem;
  readonly node: FootnoteStoryNode;
  readonly footnoteMark: string;
  readonly children: BoxEdge[];
}

export interface PlacedFootnoteColumnBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.FootnoteColumn;
  readonly children: BoxEdge<PlacedFootnoteItemBox>[];
}

export interface PlacedFootnoteContainerBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.FootnoteContainer;
  readonly isSeparator: boolean;
  readonly children: BoxEdge<PlacedFootnoteColumnBox>[];
}

export interface PlacedPageBox extends PlacedBoxBase {
  readonly kind: typeof PlacedBoxKind.Page;
  readonly node: DocumentRootNode;
  /** 1-based 物理页序号（在最终文档页面数组中的槽位，渲染期可更新）。 */
  physicalPageNumber: number;
  /** Word 分节逻辑页码（受 `pageNumberStart` 影响）。 */
  readonly pageNumber: number;
  readonly pageNumberFormat: string;
  /** 若本页包含 `NUMPAGES` 域，记录排版该页时假定的总页数（对应 `dwq`）；不含则为 `null`。 */
  readonly totalPagesVariant: number | null;
  readonly specifiedPageSize: Size2D;
  readonly bodyRect: { origin: Point2D; size: Size2D };
  readonly children: BoxEdge[];
  /** `Sic` 驱动包装器所有权引用（对应 `SCf` / `wTo`）。 */
  ownerWrapper: { page: PlacedPageBox } | null;
}

export type PlacedBox =
  | PlacedPageBox
  | PlacedSectionBox
  | PlacedTrackBox
  | PlacedParagraphBox
  | PlacedTableBox
  | PlacedTableRowBox
  | PlacedTableCellBox
  | PlacedHeaderFooterBox
  | PlacedFloatingGraphicBox
  | PlacedFootnoteContainerBox
  | PlacedFootnoteColumnBox
  | PlacedFootnoteItemBox;

// ============================================================================
// 3. 文档树索引与页码/编号格式化器 (`DocumentTreeIndex`)
// ============================================================================

export class DocumentTreeIndex {
  readonly model: WordWebDocumentModel;
  readonly root: DocumentRootNode;
  readonly nodesById = new Map<number, AnyModelNode>();
  readonly parentById = new Map<number, AnyModelNode>();
  readonly childrenById = new Map<number, AnyModelNode[]>();
  readonly hiddenNodeIds = new Set<number>();
  readonly footnotesById = new Map<number, FootnoteStoryNode>();
  readonly footnoteSeparator: FootnoteStoryNode | null;

  constructor(model: WordWebDocumentModel) {
    this.model = model;
    this.root = {
      id: model.documentRootId ?? 1,
      kind: ModelNodeKind.DocumentRoot,
      sections: model.sections ?? [],
    };
    this.footnoteSeparator = model.footnoteSeparator ?? null;
    for (const [k, story] of Object.entries(model.footnotes ?? {})) {
      const idNum = story.footnoteId ?? Number(k);
      this.footnotesById.set(idNum, story);
      this.registerSubtree(story, null);
    }
    if (this.footnoteSeparator) {
      this.registerSubtree(this.footnoteSeparator, null);
    }
    this.registerSubtree(this.root, null);
  }

  private registerSubtree(node: AnyModelNode, parent: AnyModelNode | null): void {
    this.nodesById.set(node.id, node);
    if (parent) {
      this.parentById.set(node.id, parent);
    }
    switch (node.kind) {
      case ModelNodeKind.DocumentRoot: {
        const kids = node.sections ?? [];
        this.childrenById.set(node.id, kids);
        for (const s of kids) this.registerSubtree(s, node);
        break;
      }
      case ModelNodeKind.Section: {
        const kids = node.children ?? [];
        this.childrenById.set(node.id, kids);
        for (const c of kids) this.registerSubtree(c, node);
        const hdrs = new Set<HeaderFooterNode>();
        if (node.header) hdrs.add(node.header);
        if (node.headers?.default) hdrs.add(node.headers.default);
        if (node.headers?.first) hdrs.add(node.headers.first);
        if (node.headers?.even) hdrs.add(node.headers.even);
        for (const h of hdrs) this.registerSubtree(h, node);

        const ftrs = new Set<HeaderFooterNode>();
        if (node.footer) ftrs.add(node.footer);
        if (node.footers?.default) ftrs.add(node.footers.default);
        if (node.footers?.first) ftrs.add(node.footers.first);
        if (node.footers?.even) ftrs.add(node.footers.even);
        for (const f of ftrs) this.registerSubtree(f, node);
        break;
      }
      case ModelNodeKind.Header:
      case ModelNodeKind.Footer:
      case ModelNodeKind.TableCell:
      case ModelNodeKind.FootnoteStory: {
        const kids = node.children ?? [];
        this.childrenById.set(node.id, kids);
        for (const c of kids) this.registerSubtree(c, node);
        break;
      }
      case ModelNodeKind.Table: {
        const rows = node.rows ?? [];
        this.childrenById.set(node.id, rows);
        for (const r of rows) this.registerSubtree(r, node);
        break;
      }
      case ModelNodeKind.TableRow: {
        const cells = node.cells ?? [];
        this.childrenById.set(node.id, cells);
        for (const c of cells) this.registerSubtree(c, node);
        break;
      }
      case ModelNodeKind.Paragraph: {
        this.childrenById.set(node.id, []);
        for (const fl of node.readerProps.floatingImages ?? []) {
          fl.kind = 10;
          this.nodesById.set(fl.id, fl);
          this.parentById.set(fl.id, node);
          for (const item of fl.vectorScene?.items ?? []) {
            if (item.kind === 'textbox') {
              for (const b of item.blocks) this.registerSubtree(b, fl);
            }
          }
        }
        for (const run of node.lineProps.runs) {
          if (run.kind === 1) {
            const obj = this.model.inlineObjects[String(run.imageId)];
            for (const item of obj?.vectorScene?.items ?? []) {
              if (item.kind === 'textbox') {
                for (const b of item.blocks) this.registerSubtree(b, node);
              }
            }
          }
        }
        break;
      }
      case ModelNodeKind.FloatingGraphic:
        this.childrenById.set(node.id, []);
        break;
    }
  }

  getParent(node: AnyModelNode): AnyModelNode | null {
    return this.parentById.get(node.id) ?? null;
  }

  getChildren(node: AnyModelNode): AnyModelNode[] {
    return this.childrenById.get(node.id) ?? [];
  }

  getFirstChild(node: AnyModelNode): AnyModelNode | null {
    const arr = this.childrenById.get(node.id);
    return arr && arr.length > 0 ? arr[0] : null;
  }

  getNextSibling(parent: AnyModelNode, child: AnyModelNode): AnyModelNode | null {
    const arr = this.childrenById.get(parent.id);
    if (!arr) return null;
    const idx = arr.indexOf(child);
    return idx >= 0 && idx + 1 < arr.length ? arr[idx + 1] : null;
  }

  getPrevSibling(parent: AnyModelNode, child: AnyModelNode): AnyModelNode | null {
    const arr = this.childrenById.get(parent.id);
    if (!arr) return null;
    const idx = arr.indexOf(child);
    return idx > 0 ? arr[idx - 1] : null;
  }

  isNodeMissing(node: AnyModelNode | null | undefined): boolean {
    if (!node) return true;
    return !this.nodesById.has(node.id);
  }

  isNodeHidden(node: AnyModelNode | null | undefined): boolean {
    if (!node) return false;
    return this.hiddenNodeIds.has(node.id);
  }

  /**
   * 按 Word Web `Noi` / `cSb` / `zLb` 三槽规则选择页眉或页脚故事：
   * - `slot = 0`（节首页）：仅当 `section.differentFirstPage` 为真时使用 `first`（空即无页眉），否则回退奇偶规则；
   * - `slot = 1`（偶数页）：当 `evenAndOddHeaders` 为真时使用 `even`，否则回退 `default`；
   * - `slot = 2`（奇数/默认页）：使用 `default`。
   */
  resolveHeaderFooter(section: SectionNode, isHeader: boolean, slot: 0 | 1 | 2): HeaderFooterNode | null {
    const bag = isHeader ? section.headers : section.footers;
    const fallbackDefault = isHeader ? section.header : section.footer;
    const defSlot = bag?.default ?? fallbackDefault ?? null;
    const evenOdd = Boolean(section.evenAndOddHeaders ?? this.model.meta.evenAndOddHeaders);

    if (slot === 0 && section.differentFirstPage) {
      return bag?.first ?? null;
    }
    if (slot === 1 && evenOdd) {
      return bag?.even ?? null;
    }
    if (slot === 0 && !section.differentFirstPage) {
      // 未开启首页不同时，按页码奇偶正常回退（节首页通常为奇数页，若偶数起始页则按偶页槽）
      const startNum = section.pageNumberStart ?? 1;
      if (evenOdd && startNum % 2 === 0) {
        return bag?.even ?? defSlot;
      }
    }
    return defSlot;
  }

  /**
   * 原地修改指定段落的文本内容并重算 `totalCpCount`，供增量重排闭环测试与编辑模拟调用。
   */
  editParagraphText(paragraph: ParagraphNode, newBodyText: string): void {
    const sanitized = newBodyText.replace(/\r\n/g, '\v').replace(/\n/g, '\v').replace(/\r/g, '\v');
    const baseStyle: RunStyleSpec =
      paragraph.lineProps.runs[0]?.style ?? {
        fontFamily: this.model.meta.defaultFontFamily || 'Calibri',
        fontSizeHalfPt: 22,
        bold: false,
        italic: false,
        kerning: false,
        underline: false,
        strikethrough: false,
        colorArgb: 0xff000000,
        verticalAlign: 0,
        isPageBreak: false,
        allCaps: false,
        smallCaps: false,
      };
    paragraph.lineProps.runs = [
      {
        kind: 0,
        text: `${sanitized}\r`,
        style: baseStyle,
      },
    ];
    paragraph.readerProps.fields = [];
    paragraph.readerProps.totalCpCount = sanitized.length + 1;
    paragraph.revision = (paragraph.revision ?? 0) + 1;
  }
}

/** 格式化 Word 页码与脚注序号（支持 decimal / lowerRoman / upperRoman / lowerLetter / upperLetter / chinese）。 */
export function formatWordCounter(value: number, format: string | undefined): string {
  const n = Math.max(1, Math.floor(value || 1));
  switch (format) {
    case 'lowerRoman':
      return toRoman(n).toLowerCase();
    case 'upperRoman':
      return toRoman(n);
    case 'lowerLetter':
      return toAlpha(n, false);
    case 'upperLetter':
      return toAlpha(n, true);
    case 'decimalZero':
      return n < 10 ? `0${n}` : `${n}`;
    case 'chicago': {
      const syms = ['*', '\u2020', '\u2021', '\u00a7'];
      const sym = syms[(n - 1) % syms.length];
      const rep = Math.floor((n - 1) / syms.length) + 1;
      return sym.repeat(rep);
    }
    case 'chineseCounting':
    case 'chineseCountingThousand':
    case 'ideographTraditional':
      return toChinese(n);
    default:
      return `${n}`;
  }
}

function toAlpha(n: number, upper: boolean): string {
  const base = upper ? 65 : 97;
  const idx = (n - 1) % 26;
  const count = Math.floor((n - 1) / 26) + 1;
  return String.fromCharCode(base + idx).repeat(count);
}

function toRoman(num: number): string {
  const pairs: Array<[number, string]> = [
    [1000, 'M'],
    [900, 'CM'],
    [500, 'D'],
    [400, 'CD'],
    [100, 'C'],
    [90, 'XC'],
    [50, 'L'],
    [40, 'XL'],
    [10, 'X'],
    [9, 'IX'],
    [5, 'V'],
    [4, 'IV'],
    [1, 'I'],
  ];
  let rem = Math.max(1, Math.min(3999, num));
  let out = '';
  for (const [v, sym] of pairs) {
    while (rem >= v) {
      out += sym;
      rem -= v;
    }
  }
  return out;
}

function toChinese(num: number): string {
  const digits = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
  if (num < 10) return digits[num];
  if (num === 10) return '十';
  if (num < 20) return `十${digits[num % 10]}`;
  if (num < 100) {
    const tens = digits[Math.floor(num / 10)];
    const ones = num % 10 === 0 ? '' : digits[num % 10];
    return `${tens}十${ones}`;
  }
  return `${num}`;
}

let nextSyntheticBoxSeq = 1;
export function allocPlacedBoxId(prefix: string): string {
  return `${prefix}-box-${nextSyntheticBoxSeq++}`;
}

/** 前序遍历放置盒树中的所有盒子。 */
export function walkPlacedBoxes(root: PlacedBox, visitor: (box: PlacedBox, xPx: number, yPx: number) => void, originX = 0, originY = 0): void {
  visitor(root, originX, originY);
  if ('children' in root && Array.isArray(root.children)) {
    for (const edge of root.children) {
      walkPlacedBoxes(edge.box, visitor, originX + edge.position.u, originY + edge.position.v);
    }
  }
}

/** 判断放置盒树中是否包含指定 `(node, cp)` 锚点（对应 `wlad.js` `qck` 与 `main.js` `containsPosition`）。 */
export function boxContainsNodePosition(root: PlacedBox, targetNode: AnyModelNode, cp?: number): boolean {
  let found = false;
  walkPlacedBoxes(root, (box) => {
    if (found) return;
    if (box.kind === PlacedBoxKind.Paragraph && box.node.id === targetNode.id) {
      if (cp === undefined) {
        found = true;
      } else {
        const paraBox = box as PlacedParagraphBox;
        if (cp >= paraBox.startCp && (paraBox.isEndOfParagraph || cp < paraBox.endCp)) {
          found = true;
        }
      }
    } else if (box.node.id === targetNode.id) {
      found = true;
    }
  });
  return found;
}

// ============================================================================
// 4. 分页执行器统一接口 (`PageExecutorAdapter` — 对应 `Sic` 驱动中的 `a8`)
// ============================================================================

export interface LayoutTimeBudget {
  /** 当前切片是否仍剩余时间预算（对应 `nzf`）。 */
  readonly hasRemainingTime: boolean;
}

export class UnlimitedTimeBudget implements LayoutTimeBudget {
  get hasRemainingTime(): boolean {
    return true;
  }
}

export class DeadlineTimeBudget implements LayoutTimeBudget {
  private readonly deadlineMs: number;
  constructor(budgetMs: number) {
    this.deadlineMs = performance.now() + Math.max(0.5, budgetMs / 2);
  }
  get hasRemainingTime(): boolean {
    return performance.now() < this.deadlineMs;
  }
}

export type PageExecutorResult =
  | {
      kind: 0;
      box: PlacedPageBox;
      fromCache: boolean; // 对应 oIl
    }
  | {
      kind: 1;
      needsMeasurement: boolean; // 对应 Ydb
      pendingParagraphs: ParagraphNode[]; // 对应 h7b
    };

/**
 * `WLAD Wasm` 执行器（`uik`）与 `JS Page` 执行器（`edc`）共同实现的统一分页器契约，
 * 由顶层增量调度驱动 `WordWebPaginationDriver` (`Sic`) 统一驱动。
 */
export interface PageExecutorAdapter {
  readonly executorName: 'wlad' | 'js';
  /** 排版或从缓存命中单页（对应 `cLm`）。 */
  formatPage(
    incomingBreak: PageBreakToken | null,
    budget: LayoutTimeBudget,
    totalPagesVariant: number,
    isIdlePass: boolean,
  ): PageExecutorResult;
  /** 绑定页面所有权包装器并登记可见节点与额外依赖反查表（对应 `SCf`）。 */
  registerPageOwnership(pageBox: PlacedPageBox, wrapper: { page: PlacedPageBox }): void;
  /** 释放未被新帧复用的旧页面并从缓存/反查表中注销（对应 `nDg`）。 */
  releasePageOwnership(pageBox: PlacedPageBox): void;
  /** 源节点编辑或样式失效时，标脏关联缓存页并通知驱动（对应 `Q3a`）。 */
  invalidateNode(node: AnyModelNode, onDirtyPage?: (pageBox: PlacedPageBox) => void): void;
  /** 重置整个执行器视图与全量缓存（对应 `fgi`）。 */
  resetAll(): void;
  /** 反查包含指定 `(node, cp)` 的已缓存页面（对应 `yGm`）。 */
  findPagesContainingPosition(node: AnyModelNode, cp?: number): PlacedPageBox[];
  /** 判断脏页的出站断点是否仍可安全用于增量续排（对应 `UUn`）。 */
  canResumeFromDirtyBreak(breakToken: PageBreakToken | null): boolean;
  /** 判断断点引用的节点是否已被删除（对应 `Hpc`）。 */
  isBreakInvalid(breakToken: PageBreakToken | null): boolean;
  /** 销毁底层原生视图资源。 */
  dispose(): void;
}

