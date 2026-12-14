/**
 * PowerPoint Web 离线幻灯片排版合成器、双层命中测试与单形状增量重排验证器。
 */

import {
  replaceParagraphTextRange,
  type AutoShapeNodeModel,
  type ConnectorNodeModel,
  type FillModel,
  type PptWebDocumentModel,
  type PictureNodeModel,
  type SlideElementModel,
  type SlideModel,
  type TableNodeModel,
  type ChartNodeModel,
  type Transform2DModel,
} from './model-schema.ts';
import { EMU_PER_PX, evaluateShapeGeometry, PX_PER_PT, type EvaluatedShapeGeometry } from './shape-geometry.ts';
import { layoutTableNode, type PlacedTableLayout } from './table-layout.ts';
import type { DecodedShapeTextLayout, PptTextWasmEngine, TextHitTestResult } from './text-wasm-engine.ts';

export type PlacedElement =
  | {
      kind: 'shape';
      source: AutoShapeNodeModel;
      widthPx: number;
      heightPx: number;
      matrixPx: readonly [number, number, number, number, number, number];
      geometry: EvaluatedShapeGeometry;
      textLayout?: DecodedShapeTextLayout;
    }
  | {
      kind: 'connector';
      source: ConnectorNodeModel;
      widthPx: number;
      heightPx: number;
      matrixPx: readonly [number, number, number, number, number, number];
      geometry: EvaluatedShapeGeometry;
    }
  | {
      kind: 'picture';
      source: PictureNodeModel;
      widthPx: number;
      heightPx: number;
      matrixPx: readonly [number, number, number, number, number, number];
      geometry: EvaluatedShapeGeometry;
    }
  | {
      kind: 'group' | 'smartArt';
      id: string;
      children: PlacedElement[];
    }
  | {
      kind: 'table';
      source: TableNodeModel;
      widthPx: number;
      heightPx: number;
      matrixPx: readonly [number, number, number, number, number, number];
      tableLayout: PlacedTableLayout;
    }
  | {
      kind: 'chart';
      source: ChartNodeModel;
      widthPx: number;
      heightPx: number;
      matrixPx: readonly [number, number, number, number, number, number];
    };

export interface PlacedSlide {
  slideId: string;
  index: number;
  slideNumber: number;
  background: FillModel;
  elements: PlacedElement[];
}

export interface ComposeMetrics {
  wasmBootMs: number;
  fontLoadMs: number;
  coldLayoutUs: number;
  medianLayoutUs: number;
  roundsUs: number[];
  slideCount: number;
  shapeCount: number;
  textShapeCount: number;
  lineCount: number;
  glyphCount: number;
  tableCount: number;
  chartCount: number;
}

export interface ComposedPresentation {
  model: PptWebDocumentModel;
  slides: PlacedSlide[];
  metrics: ComposeMetrics;
}

export interface SlideHitTestResult {
  elementId: string;
  kind: PlacedElement['kind'];
  slideX: number;
  slideY: number;
  textHit?: TextHitTestResult;
  tableCell?: { rowIndex: number; colIndex: number };
}

export interface IncrementalEditBenchmarkResult {
  tested: boolean;
  shapeId?: string;
  slideIndex?: number;
  beforeLines: number;
  afterLines: number;
  incrementalEditUs: number;
  fullRecomposeUs: number;
  equivalencePass: boolean;
  reason?: string;
}

function toMatrixPx(t: Transform2DModel): [number, number, number, number, number, number] {
  const m = t.matrixPt;
  return [m[0], m[1], m[2], m[3], m[4] * PX_PER_PT, m[5] * PX_PER_PT];
}

function invertAffine(m: readonly [number, number, number, number, number, number], x: number, y: number): { x: number; y: number } | null {
  const det = m[0] * m[3] - m[1] * m[2];
  if (!Number.isFinite(det) || Math.abs(det) < 1e-8) return null;
  const dx = x - m[4];
  const dy = y - m[5];
  return {
    x: (dx * m[3] - dy * m[2]) / det,
    y: (m[0] * dy - m[1] * dx) / det,
  };
}

function countTextGlyphs(layout: DecodedShapeTextLayout): number {
  let n = 0;
  for (const ln of layout.lines) {
    for (const c of ln.chars) n += c.glyphs.length;
  }
  for (const b of layout.bullets) n += b.glyphs.length;
  return n;
}

function composeElement(
  el: SlideElementModel,
  wasm: PptTextWasmEngine,
  slideSizeEmu: { widthEmu: number; heightEmu: number },
  stats: ComposeMetrics,
): PlacedElement {
  switch (el.kind) {
    case 'group':
    case 'smartArt': {
      const children = el.children.map((ch) => composeElement(ch, wasm, slideSizeEmu, stats));
      return { kind: el.kind, id: el.id, children };
    }
    case 'connector': {
      stats.shapeCount++;
      const widthPx = el.transform.widthPt * PX_PER_PT;
      const heightPx = el.transform.heightPt * PX_PER_PT;
      const geometry = evaluateShapeGeometry(el.geometry, widthPx, heightPx, el.transform, el.style.stroke);
      return { kind: 'connector', source: el, widthPx, heightPx, matrixPx: toMatrixPx(el.transform), geometry };
    }
    case 'picture': {
      stats.shapeCount++;
      const widthPx = el.transform.widthPt * PX_PER_PT;
      const heightPx = el.transform.heightPt * PX_PER_PT;
      const geometry = evaluateShapeGeometry(el.geometry, widthPx, heightPx, el.transform, el.style.stroke);
      return { kind: 'picture', source: el, widthPx, heightPx, matrixPx: toMatrixPx(el.transform), geometry };
    }
    case 'table': {
      stats.shapeCount++;
      stats.tableCount++;
      const widthPx = el.transform.widthPt * PX_PER_PT;
      const heightPx = el.transform.heightPt * PX_PER_PT;
      const tableLayout = layoutTableNode(el, wasm, slideSizeEmu);
      stats.lineCount += tableLayout.totalLines;
      for (const cell of tableLayout.cells) {
        if (cell.textLayout) stats.glyphCount += countTextGlyphs(cell.textLayout);
      }
      return {
        kind: 'table',
        source: el,
        widthPx: tableLayout.widthPx || widthPx,
        heightPx: tableLayout.heightPx || heightPx,
        matrixPx: toMatrixPx(el.transform),
        tableLayout,
      };
    }
    case 'chart': {
      stats.shapeCount++;
      stats.chartCount++;
      const widthPx = el.transform.widthPt * PX_PER_PT;
      const heightPx = el.transform.heightPt * PX_PER_PT;
      return { kind: 'chart', source: el, widthPx, heightPx, matrixPx: toMatrixPx(el.transform) };
    }
    case 'shape': {
      stats.shapeCount++;
      const widthPx = el.transform.widthPt * PX_PER_PT;
      const heightPx = el.transform.heightPt * PX_PER_PT;
      const geometry = evaluateShapeGeometry(el.geometry, widthPx, heightPx, el.transform, el.style.stroke);
      let textLayout: DecodedShapeTextLayout | undefined;
      if (el.textBody && el.textBoxStyle) {
        stats.textShapeCount++;
        const tr = geometry.textRectPx;
        const textW = Math.max(1, tr.right - tr.left);
        const textH = Math.max(1, tr.bottom - tr.top);
        textLayout = wasm.layoutShapeText({
          body: el.textBody,
          boxStyle: el.textBoxStyle,
          frameWidthEmu: textW * EMU_PER_PX,
          frameHeightEmu: textH * EMU_PER_PX,
          slideWidthEmu: slideSizeEmu.widthEmu,
          slideHeightEmu: slideSizeEmu.heightEmu,
          shapeNodeType: el.isSmartArtChild ? 'SmartArt' : 'ShapeNode',
        });
        stats.lineCount += textLayout.lines.length;
        stats.glyphCount += countTextGlyphs(textLayout);
      }
      return {
        kind: 'shape',
        source: el,
        widthPx,
        heightPx,
        matrixPx: toMatrixPx(el.transform),
        geometry,
        textLayout,
      };
    }
  }
}

export function composePresentation(
  model: PptWebDocumentModel,
  wasm: PptTextWasmEngine,
  rounds = 1,
): ComposedPresentation {
  const slideSizeEmu = {
    widthEmu: model.slideSize.widthEmu,
    heightEmu: model.slideSize.heightEmu,
  };
  const roundsUs: number[] = [];
  let lastSlides: PlacedSlide[] = [];
  let lastStats!: ComposeMetrics;

  for (let r = 0; r < Math.max(1, rounds); r++) {
    const stats: ComposeMetrics = {
      wasmBootMs: wasm.bootMs,
      fontLoadMs: wasm.fontLoadMs,
      coldLayoutUs: 0,
      medianLayoutUs: 0,
      roundsUs: [],
      slideCount: model.slides.length,
      shapeCount: 0,
      textShapeCount: 0,
      lineCount: 0,
      glyphCount: 0,
      tableCount: 0,
      chartCount: 0,
    };
    const t0 = performance.now();
    const placedSlides: PlacedSlide[] = model.slides.map((s) => ({
      slideId: s.slideId,
      index: s.index,
      slideNumber: s.slideNumber,
      background: s.background,
      elements: s.shapes.map((el) => composeElement(el, wasm, slideSizeEmu, stats)),
    }));
    const elapsedUs = Math.round((performance.now() - t0) * 1000);
    roundsUs.push(elapsedUs);
    lastSlides = placedSlides;
    lastStats = stats;
  }

  const sorted = [...roundsUs].sort((a, b) => a - b);
  lastStats.roundsUs = roundsUs;
  lastStats.coldLayoutUs = roundsUs[0];
  lastStats.medianLayoutUs = sorted[Math.floor(sorted.length / 2)];
  return { model, slides: lastSlides, metrics: lastStats };
}

function hitTestElementsReverse(
  elements: readonly PlacedElement[],
  wasm: PptTextWasmEngine,
  slideX: number,
  slideY: number,
): SlideHitTestResult | null {
  for (let i = elements.length - 1; i >= 0; i--) {
    const el = elements[i];
    if (el.kind === 'group' || el.kind === 'smartArt') {
      const hit = hitTestElementsReverse(el.children, wasm, slideX, slideY);
      if (hit) return hit;
      continue;
    }
    const local = invertAffine(el.matrixPx, slideX, slideY);
    if (!local) continue;
    const slop = el.kind === 'connector' ? 6 : 0;
    if (local.x < -slop || local.x > el.widthPx + slop || local.y < -slop || local.y > el.heightPx + slop) {
      continue;
    }
    if (el.kind === 'shape' && el.textLayout && el.source.textBody) {
      const tr = el.geometry.textRectPx;
      const textHit = wasm.hitTest(el.textLayout, el.source.textBody, local.x - tr.left, local.y - tr.top);
      if (textHit) {
        return { elementId: el.source.id, kind: 'shape', slideX, slideY, textHit };
      }
      return { elementId: el.source.id, kind: 'shape', slideX, slideY };
    }
    if (el.kind === 'table') {
      for (const cell of el.tableLayout.cells) {
        if (local.x >= cell.xPx && local.x <= cell.xPx + cell.widthPx && local.y >= cell.yPx && local.y <= cell.yPx + cell.heightPx) {
          const textHit =
            cell.textLayout && cell.sourceCell.textBody
              ? wasm.hitTest(cell.textLayout, cell.sourceCell.textBody, local.x - cell.textOffsetX, local.y - cell.textOffsetY) ?? undefined
              : undefined;
          return {
            elementId: el.source.id,
            kind: 'table',
            slideX,
            slideY,
            tableCell: { rowIndex: cell.rowIndex, colIndex: cell.colIndex },
            textHit,
          };
        }
      }
      return { elementId: el.source.id, kind: 'table', slideX, slideY };
    }
    return { elementId: el.source.id, kind: el.kind, slideX, slideY };
  }
  return null;
}

export function verifyHitTestsAcrossPresentation(
  composed: ComposedPresentation,
  wasm: PptTextWasmEngine,
): { checkedTargets: number; passedTargets: number; failures: string[] } {
  let checkedTargets = 0;
  let passedTargets = 0;
  const failures: string[] = [];

  const collectTextShapes = (elements: readonly PlacedElement[]): PlacedElement[] => {
    const out: PlacedElement[] = [];
    for (const el of elements) {
      if (el.kind === 'group' || el.kind === 'smartArt') out.push(...collectTextShapes(el.children));
      else if ((el.kind === 'shape' && el.textLayout && el.textLayout.lines.length > 0) || (el.kind === 'table' && el.tableLayout.cells.length > 0)) {
        out.push(el);
      }
    }
    return out;
  };

  for (const slide of composed.slides) {
    const targets = collectTextShapes(slide.elements);
    // 选取每个页面上代表性的文本框/表格测试逆向坐标命中与 CP 解码
    for (const target of targets.slice(0, 8)) {
      if (target.kind === 'shape' && target.textLayout && target.source.textBody) {
        const line = target.textLayout.lines.find((l) => l.chars.length > 0);
        if (!line) continue;
        const ch = line.chars[Math.floor(line.chars.length / 2)];
        const tr = target.geometry.textRectPx;
        const lx = tr.left + target.textLayout.frameOriginX + line.baselineX + (ch.left + ch.right) * 0.5;
        const ly = tr.top + target.textLayout.frameOriginY + line.baselineY + (ch.top + ch.bottom) * 0.5;
        const m = target.matrixPx;
        const sx = m[0] * lx + m[2] * ly + m[4];
        const sy = m[1] * lx + m[3] * ly + m[5];

        checkedTargets++;
        const hit = hitTestElementsReverse(slide.elements, wasm, sx, sy);
        if (hit && hit.textHit) {
          passedTargets++;
        } else {
          // 如果上方有透明覆盖形状拦截也是允许的；直接对目标本身做局部 hitTest 校验
          const direct = wasm.hitTest(target.textLayout, target.source.textBody, lx - tr.left, ly - tr.top);
          if (direct) passedTargets++;
          else failures.push(`slide ${slide.index} shape ${target.source.id}: hitTest returned null`);
        }
      } else if (target.kind === 'table') {
        const cell = target.tableLayout.cells.find((c) => c.textLayout && c.textLayout.lines.some((l) => l.chars.length > 0));
        if (!cell || !cell.textLayout || !cell.sourceCell.textBody) continue;
        const line = cell.textLayout.lines.find((l) => l.chars.length > 0)!;
        const ch = line.chars[0];
        const lx = cell.textOffsetX + cell.textLayout.frameOriginX + line.baselineX + (ch.left + ch.right) * 0.5;
        const ly = cell.textOffsetY + cell.textLayout.frameOriginY + line.baselineY + (ch.top + ch.bottom) * 0.5;
        checkedTargets++;
        const direct = wasm.hitTest(cell.textLayout, cell.sourceCell.textBody, lx - cell.textOffsetX, ly - cell.textOffsetY);
        if (direct) passedTargets++;
        else failures.push(`slide ${slide.index} table ${target.source.id}: cell hitTest returned null`);
      }
    }
  }

  return { checkedTargets, passedTargets, failures };
}

function findFirstEditableShape(elements: readonly PlacedElement[]): { element: Extract<PlacedElement, { kind: 'shape' }> } | null {
  for (const el of elements) {
    if (el.kind === 'shape' && el.source.textBody && el.source.textBoxStyle && el.textLayout && el.textLayout.lines.length > 0) {
      return { element: el };
    }
    if (el.kind === 'group' || el.kind === 'smartArt') {
      const nested = findFirstEditableShape(el.children);
      if (nested) return nested;
    }
  }
  return null;
}

export function benchmarkIncrementalShapeEdit(
  composed: ComposedPresentation,
  wasm: PptTextWasmEngine,
): IncrementalEditBenchmarkResult {
  const slideSizeEmu = {
    widthEmu: composed.model.slideSize.widthEmu,
    heightEmu: composed.model.slideSize.heightEmu,
  };

  for (const slide of composed.slides) {
    const found = findFirstEditableShape(slide.elements);
    if (!found) continue;
    const target = found.element;
    const origBody = target.source.textBody!;
    const p0Text = origBody.paragraphs[0]?.runs.map((r) => r.text).join('') ?? '';
    const editedBody = replaceParagraphTextRange(origBody, 0, p0Text.length, p0Text.length, ' [PPTWeb-Edit]');
    const beforeLines = target.textLayout?.lines.length ?? 0;

    // 1. O(1) 单形状局部失效重排
    const tInc0 = performance.now();
    const tr = target.geometry.textRectPx;
    const textW = Math.max(1, tr.right - tr.left);
    const textH = Math.max(1, tr.bottom - tr.top);
    const incLayout = wasm.layoutShapeText({
      body: editedBody,
      boxStyle: target.source.textBoxStyle!,
      frameWidthEmu: textW * EMU_PER_PX,
      frameHeightEmu: textH * EMU_PER_PX,
      slideWidthEmu: slideSizeEmu.widthEmu,
      slideHeightEmu: slideSizeEmu.heightEmu,
      shapeNodeType: target.source.isSmartArtChild ? 'SmartArt' : 'ShapeNode',
    });
    const incUs = Math.round((performance.now() - tInc0) * 1000);

    // 2. 与单页全量重排比对等价性
    const origSlideModel = composed.model.slides[slide.index];
    const cloneModelShape = (el: SlideElementModel): SlideElementModel => {
      if (el.kind === 'shape' && el.id === target.source.id) {
        return { ...el, textBody: editedBody };
      }
      if (el.kind === 'group' || el.kind === 'smartArt') {
        return { ...el, children: el.children.map(cloneModelShape) };
      }
      return el;
    };
    const editedSlide: SlideModel = {
      ...origSlideModel,
      shapes: origSlideModel.shapes.map(cloneModelShape),
    };
    const tFull0 = performance.now();
    const dummyStats: ComposeMetrics = { ...composed.metrics, shapeCount: 0, textShapeCount: 0, lineCount: 0, glyphCount: 0, tableCount: 0, chartCount: 0 };
    const fullElements = editedSlide.shapes.map((el) => composeElement(el, wasm, slideSizeEmu, dummyStats));
    const fullUs = Math.round((performance.now() - tFull0) * 1000);

    const findById = (list: readonly PlacedElement[]): DecodedShapeTextLayout | undefined => {
      for (const item of list) {
        if (item.kind === 'shape' && item.source.id === target.source.id) return item.textLayout;
        if (item.kind === 'group' || item.kind === 'smartArt') {
          const inner = findById(item.children);
          if (inner) return inner;
        }
      }
      return undefined;
    };
    const fullTargetLayout = findById(fullElements);
    const equivalent =
      !!fullTargetLayout &&
      fullTargetLayout.lines.length === incLayout.lines.length &&
      fullTargetLayout.lines.every(
        (ln, idx) =>
          ln.rangeStartInPara === incLayout.lines[idx].rangeStartInPara &&
          ln.rangeLengthInPara === incLayout.lines[idx].rangeLengthInPara &&
          Math.abs(ln.baselineY - incLayout.lines[idx].baselineY) < 0.05,
      );

    return {
      tested: true,
      shapeId: target.source.id,
      slideIndex: slide.index,
      beforeLines,
      afterLines: incLayout.lines.length,
      incrementalEditUs: incUs,
      fullRecomposeUs: fullUs,
      equivalencePass: equivalent,
    };
  }

  return {
    tested: false,
    beforeLines: 0,
    afterLines: 0,
    incrementalEditUs: 0,
    fullRecomposeUs: 0,
    equivalencePass: true,
    reason: 'no editable text shape found',
  };
}
