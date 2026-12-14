/**
 * PowerPoint Web 高保真矢量 SVG 渲染器。
 *
 * 将 `composePresentation` 生成的几何形状（193 种 OARTSPT + 自定义几何 + 渐变/明暗填充 + 虚线/箭头 + 阴影）、
 * 裁剪位图、2 层表格、SmartArt 图示（含 `txXfrm`）、`Gc2Chart` 矢量图表以及
 * `textlayout_opt.wasm` 原生 4096-EM 贝塞尔字形轮廓合成为可脱离浏览器缩放的标准 SVG 文件。
 */

import fs from 'node:fs';
import path from 'node:path';
import { renderChartSceneGraphToSvg } from './chart-player.ts';
import type {
  FillModel,
  ResourceEntryModel,
  StrokeModel,
} from './model-schema.ts';
import {
  applyFillModeToArgb,
  argbToCssColor,
  computeStrokeDashArrayPx,
  describeShadowSvgFilter,
  PX_PER_PT,
} from './shape-geometry.ts';
import type { ComposedPresentation, PlacedElement, PlacedSlide } from './slide-composer.ts';
import type { DecodedShapeTextLayout, PlacedGlyphInstance } from './text-wasm-engine.ts';

function escXml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fmt(v: number): string {
  return Number.isFinite(v) ? v.toFixed(2) : '0';
}

function fmtPrecise(v: number): string {
  return Number.isFinite(v) ? v.toFixed(5) : '0';
}

interface RenderContext {
  defs: string[];
  resources: Readonly<Record<string, ResourceEntryModel>>;
  slideBackground: FillModel;
  slideWidthPx: number;
  slideHeightPx: number;
  idSeq: number;
}

function nextId(ctx: RenderContext, prefix: string): string {
  return `${prefix}_${ctx.idSeq++}`;
}

function emitFillAttr(
  ctx: RenderContext,
  fill: FillModel | null | undefined,
  boxW: number,
  boxH: number,
  fillMode: 0 | 1 | 2 | 3 | 4 | 5 = 1,
): { fillAttr: string; imageLayerSvg?: string } {
  if (!fill || fillMode === 0) return { fillAttr: 'none' };

  switch (fill.kind) {
    case 'solid': {
      const modArgb = applyFillModeToArgb(fill.colorArgb, fillMode);
      return { fillAttr: argbToCssColor(modArgb) };
    }
    case 'pattern': {
      const pid = nextId(ctx, 'pat');
      const fg = argbToCssColor(applyFillModeToArgb(fill.foregroundArgb, fillMode));
      const bg = argbToCssColor(applyFillModeToArgb(fill.backgroundArgb, fillMode));
      ctx.defs.push(
        `<pattern id="${pid}" width="6" height="6" patternUnits="userSpaceOnUse"><rect width="6" height="6" fill="${bg}"/><path d="M0 0L6 6M6 0L0 6" stroke="${fg}" stroke-width="1"/></pattern>`,
      );
      return { fillAttr: `url(#${pid})` };
    }
    case 'linear': {
      if (fill.stops.length === 0) return { fillAttr: 'none' };
      const gid = nextId(ctx, 'lgrad');
      const rad = ((fill.angleDeg + 180) * Math.PI) / 180;
      const x1 = 0.5 - 0.5 * Math.cos(rad);
      const y1 = 0.5 - 0.5 * Math.sin(rad);
      const x2 = 0.5 + 0.5 * Math.cos(rad);
      const y2 = 0.5 + 0.5 * Math.sin(rad);
      const stopsXml = fill.stops
        .map((st) => {
          const col = argbToCssColor(applyFillModeToArgb(st.colorArgb, fillMode));
          return `<stop offset="${(st.offset * 100).toFixed(1)}%" stop-color="${col}"/>`;
        })
        .join('');
      ctx.defs.push(`<linearGradient id="${gid}" x1="${fmt(x1)}" y1="${fmt(y1)}" x2="${fmt(x2)}" y2="${fmt(y2)}">${stopsXml}</linearGradient>`);
      return { fillAttr: `url(#${gid})` };
    }
    case 'radial': {
      if (fill.stops.length === 0) return { fillAttr: 'none' };
      const gid = nextId(ctx, 'rgrad');
      const stopsXml = fill.stops
        .map((st) => {
          const col = argbToCssColor(applyFillModeToArgb(st.colorArgb, fillMode));
          return `<stop offset="${(st.offset * 100).toFixed(1)}%" stop-color="${col}"/>`;
        })
        .join('');
      ctx.defs.push(`<radialGradient id="${gid}" cx="0.5" cy="0.5" r="0.7">${stopsXml}</radialGradient>`);
      return { fillAttr: `url(#${gid})` };
    }
    case 'picture': {
      const res = fill.resourceKey ? ctx.resources[fill.resourceKey] : undefined;
      if (!res) return { fillAttr: 'none' };
      const crop = fill.crop ?? { left: 0, top: 0, right: 0, bottom: 0 };
      const cropW = Math.max(0.01, 1 - crop.left - crop.right);
      const cropH = Math.max(0.01, 1 - crop.top - crop.bottom);
      const imgW = boxW / cropW;
      const imgH = boxH / cropH;
      const imgX = -crop.left * imgW;
      const imgY = -crop.top * imgH;
      const opAttr = fill.opacity !== undefined && fill.opacity < 1 ? ` opacity="${fill.opacity.toFixed(3)}"` : '';
      return {
        fillAttr: 'none',
        imageLayerSvg: `<image href="${escXml(res.dataUri)}" x="${fmt(imgX)}" y="${fmt(imgY)}" width="${fmt(imgW)}" height="${fmt(imgH)}" preserveAspectRatio="none"${opAttr}/>`,
      };
    }
  }
}

function strokeAttrs(stroke: StrokeModel | null | undefined): string {
  if (!stroke || stroke.widthPt <= 0 || ((stroke.colorArgb >>> 24) & 0xff) === 0) {
    return 'stroke="none"';
  }
  const color = argbToCssColor(stroke.colorArgb);
  const wPx = Math.max(0.5, stroke.widthPt * PX_PER_PT);
  const cap = stroke.cap === 'flat' ? 'butt' : stroke.cap;
  const dash = computeStrokeDashArrayPx(stroke);
  const dashAttr = dash ? ` stroke-dasharray="${dash.map((d) => fmt(d)).join(' ')}"` : '';
  return `stroke="${color}" stroke-width="${fmt(wPx)}" stroke-linecap="${cap}" stroke-linejoin="${stroke.join}"${dashAttr}`;
}

function renderGlyphInstance(
  g: PlacedGlyphInstance,
  glyphStore: Map<string, { svgD: string }>,
  absX: number,
  absY: number,
): string {
  const entry = glyphStore.get(`${g.fontInfo}::${g.glyphId}`);
  if (!entry || !entry.svgD) return '';
  const scale = (g.sizeEmu / EMU_SCALE_DIVISOR);
  const opAttr = g.opacity < 0.998 ? ` fill-opacity="${g.opacity.toFixed(3)}"` : '';
  return `<path d="${entry.svgD}" fill="${g.color}"${opAttr} transform="translate(${fmt(absX)},${fmt(absY)}) scale(${fmtPrecise(scale)})"/>`;
}

const EMU_SCALE_DIVISOR = 9525 * 4096;

function renderWasmTextLayout(
  ctx: RenderContext,
  layout: DecodedShapeTextLayout,
  widthPx: number,
  heightPx: number,
  textRect: { left: number; top: number; right: number; bottom: number },
  compensateTextFlipH: boolean,
  verticalOverflowClip: boolean,
  customTextTransform?: readonly [number, number, number, number, number, number],
): string {
  const trW = Math.max(1, textRect.right - textRect.left);
  const trH = Math.max(1, textRect.bottom - textRect.top);
  const parts: string[] = [];

  for (const bullet of layout.bullets) {
    for (const g of bullet.glyphs) {
      const gx = layout.frameOriginX + bullet.baselineX + g.offsetX;
      const gy = layout.frameOriginY + bullet.baselineY + g.offsetY;
      const svg = renderGlyphInstance(g, layout.glyphStore, gx, gy);
      if (svg) parts.push(svg);
    }
  }

  for (const ln of layout.lines) {
    const baseX = layout.frameOriginX + ln.baselineX;
    const baseY = layout.frameOriginY + ln.baselineY;

    // 1. 高亮底色条
    for (const st of ln.strokes) {
      if (st.kind !== 'highlight') continue;
      const rx = baseX + st.startX;
      const ry = baseY + ln.bounds.top;
      const rw = Math.max(0, st.endX - st.startX);
      const rh = Math.max(0, ln.bounds.bottom - ln.bounds.top);
      parts.push(`<rect x="${fmt(rx)}" y="${fmt(ry)}" width="${fmt(rw)}" height="${fmt(rh)}" fill="${st.color}" fill-opacity="${st.opacity.toFixed(3)}"/>`);
    }

    // 2. Wasm 4096-EM 矢量字形路径
    for (const ch of ln.chars) {
      for (const g of ch.glyphs) {
        const gx = baseX + g.offsetX;
        const gy = baseY + g.offsetY;
        const svg = renderGlyphInstance(g, layout.glyphStore, gx, gy);
        if (svg) parts.push(svg);
      }
    }

    // 3. 下划线与删除线
    for (const st of ln.strokes) {
      if (st.kind === 'highlight') continue;
      const x1 = baseX + st.startX;
      const x2 = baseX + st.endX;
      const y = baseY + st.yOffsetPx;
      const opAttr = st.opacity < 0.998 ? ` stroke-opacity="${st.opacity.toFixed(3)}"` : '';
      const dashAttr = st.styleType.includes('dot')
        ? ` stroke-dasharray="${fmt(st.thicknessPx)} ${fmt(st.thicknessPx * 2)}"`
        : st.styleType.includes('dash')
          ? ` stroke-dasharray="${fmt(st.thicknessPx * 3)} ${fmt(st.thicknessPx * 2)}"`
          : '';
      parts.push(`<line x1="${fmt(x1)}" y1="${fmt(y)}" x2="${fmt(x2)}" y2="${fmt(y)}" stroke="${st.color}" stroke-width="${fmt(st.thicknessPx)}"${opAttr}${dashAttr}/>`);
    }
  }

  if (parts.length === 0) return '';

  let innerSvg = parts.join('');
  if (Math.abs(layout.frameAngleDeg) > 0.05) {
    const px = layout.framePivotX || trW * 0.5;
    const py = layout.framePivotY || trH * 0.5;
    innerSvg = `<g transform="rotate(${fmt(layout.frameAngleDeg)},${fmt(px)},${fmt(py)})">${innerSvg}</g>`;
  }

  let clipAttr = '';
  if (verticalOverflowClip || layout.clipRect) {
    const cid = nextId(ctx, 'tclip');
    const cl = layout.clipRect?.left ?? 0;
    const ct = layout.clipRect?.top ?? 0;
    const cr = layout.clipRect?.right ?? trW;
    const cb = layout.clipRect?.bottom ?? trH;
    ctx.defs.push(`<clipPath id="${cid}"><rect x="${fmt(cl)}" y="${fmt(ct)}" width="${fmt(Math.max(0, cr - cl))}" height="${fmt(Math.max(0, cb - ct))}"/></clipPath>`);
    clipAttr = ` clip-path="url(#${cid})"`;
  }

  let wrapperXform = `translate(${fmt(textRect.left)},${fmt(textRect.top)})`;
  if (customTextTransform) {
    const [a, b, c, d, tx, ty] = customTextTransform;
    wrapperXform = `matrix(${fmtPrecise(a)},${fmtPrecise(b)},${fmtPrecise(c)},${fmtPrecise(d)},${fmt(tx * widthPx)},${fmt(ty * heightPx)}) translate(${fmt(textRect.left)},${fmt(textRect.top)})`;
  }
  if (compensateTextFlipH) {
    // 局部水平镜像补偿：先平移至形状宽度再 scale(-1, 1)，与外层负行列式矩阵组合后保证文字正立不镜像
    return `<g transform="translate(${fmt(widthPx)},0) scale(-1,1)"><g transform="${wrapperXform}"${clipAttr}>${innerSvg}</g></g>`;
  }
  return `<g transform="${wrapperXform}"${clipAttr}>${innerSvg}</g>`;
}

function renderPlacedElement(ctx: RenderContext, el: PlacedElement): string {
  if (el.kind === 'group' || el.kind === 'smartArt') {
    return el.children.map((ch) => renderPlacedElement(ctx, ch)).join('');
  }

  const m = el.matrixPx;
  const matrixAttr = `matrix(${fmtPrecise(m[0])},${fmtPrecise(m[1])},${fmtPrecise(m[2])},${fmtPrecise(m[3])},${fmt(m[4])},${fmt(m[5])})`;

  if (el.kind === 'connector') {
    const stroke = el.source.style.stroke;
    const sAttr = strokeAttrs(stroke);
    const pathsXml = el.geometry.subPaths
      .map((sp) => `<path d="${sp.svgD}" fill="none" ${sAttr}/>`)
      .join('');
    const arrowXml: string[] = [];
    const arrowFill = stroke ? argbToCssColor(stroke.colorArgb) : 'none';
    if (el.geometry.headArrow) {
      arrowXml.push(
        el.geometry.headArrow.strokeOnly
          ? `<path d="${el.geometry.headArrow.svgD}" fill="none" ${sAttr}/>`
          : `<path d="${el.geometry.headArrow.svgD}" fill="${arrowFill}" stroke="none"/>`,
      );
    }
    if (el.geometry.tailArrow) {
      arrowXml.push(
        el.geometry.tailArrow.strokeOnly
          ? `<path d="${el.geometry.tailArrow.svgD}" fill="none" ${sAttr}/>`
          : `<path d="${el.geometry.tailArrow.svgD}" fill="${arrowFill}" stroke="none"/>`,
      );
    }
    return `<g transform="${matrixAttr}">${pathsXml}${arrowXml.join('')}</g>`;
  }

  if (el.kind === 'picture') {
    const pic = el.source;
    const res = pic.resourceKey ? ctx.resources[pic.resourceKey] : undefined;
    const clipD = el.geometry.subPaths[0]?.svgD ?? `M0 0 L${fmt(el.widthPx)} 0 L${fmt(el.widthPx)} ${fmt(el.heightPx)} L0 ${fmt(el.heightPx)} Z`;
    const cid = nextId(ctx, 'pclip');
    ctx.defs.push(`<clipPath id="${cid}"><path d="${clipD}" clip-rule="evenodd"/></clipPath>`);

    let filterAttr = '';
    if (pic.style.shadow) {
      const fid = nextId(ctx, 'shdw');
      ctx.defs.push(describeShadowSvgFilter(fid, pic.style.shadow));
      filterAttr = ` filter="url(#${fid})"`;
    }

    const parts: string[] = [];
    if (res) {
      const crop = pic.crop;
      const cw = Math.max(0.01, 1 - crop.left - crop.right);
      const ch = Math.max(0.01, 1 - crop.top - crop.bottom);
      const imgW = el.widthPx / cw;
      const imgH = el.heightPx / ch;
      const imgX = -crop.left * imgW;
      const imgY = -crop.top * imgH;
      const op = pic.opacity < 0.998 ? ` opacity="${pic.opacity.toFixed(3)}"` : '';
      parts.push(
        `<g clip-path="url(#${cid})"><image href="${escXml(res.dataUri)}" x="${fmt(imgX)}" y="${fmt(imgY)}" width="${fmt(imgW)}" height="${fmt(imgH)}" preserveAspectRatio="none"${op}/></g>`,
      );
    } else {
      parts.push(`<path d="${clipD}" fill="#f1f5f9" stroke="#cbd5e1" stroke-width="1"/>`);
    }
    if (pic.style.stroke) {
      parts.push(`<path d="${clipD}" fill="none" ${strokeAttrs(pic.style.stroke)}/>`);
    }
    return `<g transform="${matrixAttr}"${filterAttr}>${parts.join('')}</g>`;
  }

  if (el.kind === 'chart') {
    if (el.source.sceneGraph) {
      const res = renderChartSceneGraphToSvg(el.source.sceneGraph, nextId(ctx, 'chart'));
      return `<g transform="${matrixAttr}">${res.svgFragment}</g>`;
    }
    return `<g transform="${matrixAttr}"><rect width="${fmt(el.widthPx)}" height="${fmt(el.heightPx)}" fill="#f8fafc" stroke="#94a3b8" stroke-dasharray="4 3"/></g>`;
  }

  if (el.kind === 'table') {
    const tbl = el.tableLayout;
    const bgParts: string[] = [];
    const textParts: string[] = [];
    if (tbl.backgroundFill) {
      const bf = emitFillAttr(ctx, tbl.backgroundFill, tbl.widthPx, tbl.heightPx, 1);
      if (bf.imageLayerSvg) bgParts.push(bf.imageLayerSvg);
      else if (bf.fillAttr !== 'none') {
        bgParts.push(`<rect x="0" y="0" width="${fmt(tbl.widthPx)}" height="${fmt(tbl.heightPx)}" fill="${bf.fillAttr}"/>`);
      }
    }

    for (const cell of tbl.cells) {
      if (cell.fill) {
        const cf = emitFillAttr(ctx, cell.fill, cell.widthPx, cell.heightPx, 1);
        if (cf.imageLayerSvg) {
          bgParts.push(`<g transform="translate(${fmt(cell.xPx)},${fmt(cell.yPx)})">${cf.imageLayerSvg}</g>`);
        } else if (cf.fillAttr !== 'none') {
          bgParts.push(
            `<rect x="${fmt(cell.xPx)}" y="${fmt(cell.yPx)}" width="${fmt(cell.widthPx)}" height="${fmt(cell.heightPx)}" fill="${cf.fillAttr}"/>`,
          );
        }
      }
      const b = cell.borders;
      if (b.top) bgParts.push(`<line x1="${fmt(cell.xPx)}" y1="${fmt(cell.yPx)}" x2="${fmt(cell.xPx + cell.widthPx)}" y2="${fmt(cell.yPx)}" ${strokeAttrs(b.top)}/>`);
      if (b.bottom) bgParts.push(`<line x1="${fmt(cell.xPx)}" y1="${fmt(cell.yPx + cell.heightPx)}" x2="${fmt(cell.xPx + cell.widthPx)}" y2="${fmt(cell.yPx + cell.heightPx)}" ${strokeAttrs(b.bottom)}/>`);
      if (b.left) bgParts.push(`<line x1="${fmt(cell.xPx)}" y1="${fmt(cell.yPx)}" x2="${fmt(cell.xPx)}" y2="${fmt(cell.yPx + cell.heightPx)}" ${strokeAttrs(b.left)}/>`);
      if (b.right) bgParts.push(`<line x1="${fmt(cell.xPx + cell.widthPx)}" y1="${fmt(cell.yPx)}" x2="${fmt(cell.xPx + cell.widthPx)}" y2="${fmt(cell.yPx + cell.heightPx)}" ${strokeAttrs(b.right)}/>`);
      if (b.diagDown) bgParts.push(`<line x1="${fmt(cell.xPx)}" y1="${fmt(cell.yPx)}" x2="${fmt(cell.xPx + cell.widthPx)}" y2="${fmt(cell.yPx + cell.heightPx)}" ${strokeAttrs(b.diagDown)}/>`);
      if (b.diagUp) bgParts.push(`<line x1="${fmt(cell.xPx)}" y1="${fmt(cell.yPx + cell.heightPx)}" x2="${fmt(cell.xPx + cell.widthPx)}" y2="${fmt(cell.yPx)}" ${strokeAttrs(b.diagUp)}/>`);

      if (cell.textLayout) {
        const renderedText = renderWasmTextLayout(
          ctx,
          cell.textLayout,
          cell.widthPx,
          cell.heightPx,
          { left: cell.textOffsetX, top: cell.textOffsetY, right: cell.textOffsetX + cell.widthPx, bottom: cell.textOffsetY + cell.heightPx },
          false,
          cell.sourceCell.direction !== 'horizontal',
        );
        if (renderedText) textParts.push(renderedText);
      }
    }
    return `<g transform="${matrixAttr}">${bgParts.join('')}${textParts.join('')}</g>`;
  }

  // kind === 'shape'
  const src = el.source;
  const effectiveFill: FillModel | null | undefined = src.useBackgroundFill ? ctx.slideBackground : src.style.fill;
  const stroke = src.style.stroke;
  const sAttr = strokeAttrs(stroke);

  let filterAttr = '';
  if (src.style.shadow) {
    const fid = nextId(ctx, 'shdw');
    ctx.defs.push(describeShadowSvgFilter(fid, src.style.shadow));
    filterAttr = ` filter="url(#${fid})"`;
  }

  const subPathsSvg: string[] = [];
  for (const sp of el.geometry.subPaths) {
    const fRes = emitFillAttr(ctx, effectiveFill, el.widthPx, el.heightPx, sp.fillMode);
    if (fRes.imageLayerSvg && sp.fillMode !== 0) {
      const cid = nextId(ctx, 'fclip');
      ctx.defs.push(`<clipPath id="${cid}"><path d="${sp.svgD}" clip-rule="${sp.fillRule}"/></clipPath>`);
      subPathsSvg.push(`<g clip-path="url(#${cid})">${fRes.imageLayerSvg}</g>`);
    }
    const lineAttr = sp.stroke ? sAttr : 'stroke="none"';
    if (fRes.fillAttr !== 'none' || sp.stroke) {
      subPathsSvg.push(`<path d="${sp.svgD}" fill="${fRes.fillAttr}" fill-rule="${sp.fillRule}" ${lineAttr}/>`);
    }
  }

  const arrowSvg: string[] = [];
  if (stroke) {
    const arrowFill = argbToCssColor(stroke.colorArgb);
    if (el.geometry.headArrow) {
      arrowSvg.push(
        el.geometry.headArrow.strokeOnly
          ? `<path d="${el.geometry.headArrow.svgD}" fill="none" ${sAttr}/>`
          : `<path d="${el.geometry.headArrow.svgD}" fill="${arrowFill}" stroke="none"/>`,
      );
    }
    if (el.geometry.tailArrow) {
      arrowSvg.push(
        el.geometry.tailArrow.strokeOnly
          ? `<path d="${el.geometry.tailArrow.svgD}" fill="none" ${sAttr}/>`
          : `<path d="${el.geometry.tailArrow.svgD}" fill="${arrowFill}" stroke="none"/>`,
      );
    }
  }

  let textSvg = '';
  if (el.textLayout) {
    textSvg = renderWasmTextLayout(
      ctx,
      el.textLayout,
      el.widthPx,
      el.heightPx,
      el.geometry.textRectPx,
      src.compensateTextFlipH,
      src.textBoxStyle?.verticalOverflow === 'clip',
      src.textTransform,
    );
  }

  return `<g transform="${matrixAttr}"${filterAttr}>${subPathsSvg.join('')}${arrowSvg.join('')}${textSvg}</g>`;
}

export function renderSlideToSvg(composed: ComposedPresentation, slide: PlacedSlide): string {
  const w = composed.model.slideSize.widthPx;
  const h = composed.model.slideSize.heightPx;
  const ctx: RenderContext = {
    defs: [],
    resources: composed.model.resources,
    slideBackground: slide.background,
    slideWidthPx: w,
    slideHeightPx: h,
    idSeq: 0,
  };

  const bgRes = emitFillAttr(ctx, slide.background, w, h, 1);
  const bgSvg = bgRes.imageLayerSvg
    ? `<rect width="${fmt(w)}" height="${fmt(h)}" fill="#ffffff"/>${bgRes.imageLayerSvg}`
    : `<rect width="${fmt(w)}" height="${fmt(h)}" fill="${bgRes.fillAttr === 'none' ? '#ffffff' : bgRes.fillAttr}"/>`;

  const bodySvg = slide.elements.map((el) => renderPlacedElement(ctx, el)).join('');

  return (
    `<?xml version="1.0" encoding="UTF-8"?>\n` +
    `<svg xmlns="http://www.w3.org/2000/svg" width="${Math.round(w)}" height="${Math.round(h)}" viewBox="0 0 ${fmt(w)} ${fmt(h)}">\n` +
    `  <defs>${ctx.defs.join('')}</defs>\n` +
    `  ${bgSvg}\n` +
    `  ${bodySvg}\n` +
    `</svg>\n`
  );
}

export function writeRenderedSlides(composed: ComposedPresentation, outDir: string): string[] {
  fs.mkdirSync(outDir, { recursive: true });
  const files: string[] = [];
  for (const slide of composed.slides) {
    const filePath = path.join(outDir, `slide_${String(slide.index + 1).padStart(3, '0')}.svg`);
    fs.writeFileSync(filePath, renderSlideToSvg(composed, slide), 'utf8');
    files.push(filePath);
  }
  return files;
}
