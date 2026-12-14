/**
 * Word Web 放置盒树（`PlacedPageBox`）的高保真矢量 SVG 渲染器与 `DisplayLine` 物化统计器。
 *
 * 严格遵循 Word 绘制层序：
 * 1. 页面纸张底色；
 * 2. 衬于文字下方的浮动图形（`behindText: true`）；
 * 3. 页眉、页脚、多栏正文、脚注分隔线与脚注正文：
 *    - 段落底纹（`shadingArgb`）、段落四周边框与段间边线（单线/双线/虚线/点线）及左页边行号；
 *    - 表格整表与单元格底纹、MS-OI29500 §17.4.66 共享边扫描线消重与权重冲突决议（单线/双线/粗细复合线/虚线/点线/对角斜线）；
 *    - 字符底纹与高亮（`highlightArgb` / `IEi` 波浪线）、`line-core.wasm` `createPath` 原生三次贝塞尔字形轮廓 `<defs>/<use>`、
 *      单/双/点下划线（支持独立下划线颜色）与单/双删除线；
 *    - 行内图片、DrawingML / VML 矢量路径、线性与径向渐变、矢量图表以及**递归经 `line-core.wasm` 排版渲染的形状内嵌文本框故事**；
 * 4. 浮于文字上方的浮动图形与文本框（`behindText: false`）。
 */

import fs from 'node:fs';
import path from 'node:path';
import { performance } from 'node:perf_hooks';
import { GLYPH_PATH_EM_PX, ModelNodeKind, PlacedBoxKind, UNITS_PER_PX } from './model-schema.ts';
import type {
  BlockNode,
  BoxEdge,
  FloatingGraphicNode,
  InlineObjectRecord,
  MediaResourceRecord,
  PageDynamicFieldContext,
  ParagraphBorderEdgeSpec,
  ParagraphNode,
  PlacedPageBox,
  PlacedParagraphBox,
  PlacedTableBox,
  PlacedTableCellBox,
  PlacedTableRowBox,
  TableBorderEdgeSpec,
  VectorFillSpec,
  VectorSceneSpec,
  VectorStrokeSpec,
  WordWebDocumentModel,
} from './model-schema.ts';
import type { LineCoreEngine, LinePaintCommand } from './line-engine.ts';

export interface RenderedLineReport {
  cp: [number, number];
  xPx: number;
  yPx: number;
  baselineYPx: number;
  heightPx: number;
  glyphs: number;
  lineNumber?: number;
}

export interface RenderedFragmentReport {
  nodeId: number;
  sourceId: string;
  story: 'body' | 'headerFooter' | 'footnote' | 'textbox';
  cp: [number, number];
  rectPx: [number, number, number, number];
  lineCount: number;
  lines: RenderedLineReport[];
}

export interface RenderedPageReport {
  pageNumber: number;
  logicalPageNumber: number;
  widthPx: number;
  heightPx: number;
  lines: number;
  bodyLines: number;
  footnoteLines: number;
  fragmentsCount: number;
  fragments: RenderedFragmentReport[];
}

export interface MaterializeAndRenderResult {
  displayRenderUs: number;
  totalLines: number;
  totalBodyLines: number;
  totalFootnoteLines: number;
  totalGlyphRuns: number;
  totalGlyphs: number;
  pagesReport: RenderedPageReport[];
  svgFiles: string[];
}

function fmt(v: number): string {
  return Number(v.toFixed(3)).toString();
}

function escapeXml(str: string): string {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function argbToCssColor(argb: number): { hex: string; opacity: number } {
  const u = argb >>> 0;
  const a = (u >>> 24) & 0xff;
  const r = (u >>> 16) & 0xff;
  const g = (u >>> 8) & 0xff;
  const b = u & 0xff;
  const hex = `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`;
  const opacity = a === 0 ? 1 : Number((a / 255).toFixed(3));
  return { hex, opacity };
}

function fillAttrFromArgb(argb: number): string {
  const { hex, opacity } = argbToCssColor(argb);
  return opacity < 0.999 ? `fill="${hex}" fill-opacity="${opacity}"` : `fill="${hex}"`;
}

function strokeAttrFromArgb(argb: number): string {
  const { hex, opacity } = argbToCssColor(argb);
  return opacity < 0.999 ? `stroke="${hex}" stroke-opacity="${opacity}"` : `stroke="${hex}"`;
}

// ============================================================================
// MS-OI29500 §17.4.66 表格边框共享边冲突决议与多带复合线绘制
// ============================================================================

interface RawTableBorderSegment {
  horizontal: boolean;
  coord: number; // 四舍五入到 0.25px 网格以便相邻单元格共享边精确对齐
  rawCoord: number;
  start: number;
  end: number;
  edge: TableBorderEdgeSpec;
}

function compareBorderPriority(a: TableBorderEdgeSpec, b: TableBorderEdgeSpec): TableBorderEdgeSpec {
  if (a.style === 'none') return b;
  if (b.style === 'none') return a;
  if (Math.abs(a.weight - b.weight) > 1e-6) {
    return a.weight > b.weight ? a : b;
  }
  if (a.precedence !== b.precedence) {
    return a.precedence < b.precedence ? a : b;
  }
  const ar = (a.colorArgb >>> 16) & 0xff;
  const ag = (a.colorArgb >>> 8) & 0xff;
  const ab = a.colorArgb & 0xff;
  const br = (b.colorArgb >>> 16) & 0xff;
  const bg = (b.colorArgb >>> 8) & 0xff;
  const bb = b.colorArgb & 0xff;
  const lumA = ar + ab + 2 * ag;
  const lumB = br + bb + 2 * bg;
  if (lumA !== lumB) return lumA < lumB ? a : b;
  return a;
}

function snapQuarterPx(v: number): number {
  return Math.round(v * 4) / 4;
}

function emitTableBorderEdgeLine(
  out: string[],
  horizontal: boolean,
  coord: number,
  start: number,
  end: number,
  edge: TableBorderEdgeSpec,
): void {
  if (edge.style === 'none' || end - start <= 0.1) return;
  const strokeColor = strokeAttrFromArgb(edge.colorArgb);
  let dashAttr = '';
  if (edge.style === 'dashed') {
    const w = Math.max(1, edge.widthPx);
    dashAttr = ` stroke-dasharray="${fmt(w * 3.5)} ${fmt(w * 2)}"`;
  } else if (edge.style === 'dotted') {
    const w = Math.max(0.8, edge.widthPx);
    dashAttr = ` stroke-dasharray="${fmt(w)} ${fmt(w * 1.8)}"`;
  }

  const bands = edge.bandsPx && edge.bandsPx.length > 0 ? edge.bandsPx : [Math.max(0.6, edge.widthPx)];
  if (bands.length === 1) {
    const sw = fmt(Math.max(0.5, bands[0]));
    if (horizontal) {
      out.push(
        `<line x1="${fmt(start)}" y1="${fmt(coord)}" x2="${fmt(end)}" y2="${fmt(coord)}" ${strokeColor} stroke-width="${sw}" stroke-linecap="square"${dashAttr}/>`,
      );
    } else {
      out.push(
        `<line x1="${fmt(coord)}" y1="${fmt(start)}" x2="${fmt(coord)}" y2="${fmt(end)}" ${strokeColor} stroke-width="${sw}" stroke-linecap="square"${dashAttr}/>`,
      );
    }
    return;
  }

  let totalThickness = 0;
  for (const b of bands) totalThickness += b;
  let offset = -totalThickness / 2;
  for (let i = 0; i < bands.length; i++) {
    const bw = bands[i];
    if (i % 2 === 0) {
      const center = coord + offset + bw / 2;
      if (horizontal) {
        out.push(
          `<line x1="${fmt(start)}" y1="${fmt(center)}" x2="${fmt(end)}" y2="${fmt(center)}" ${strokeColor} stroke-width="${fmt(bw)}"/>`,
        );
      } else {
        out.push(
          `<line x1="${fmt(center)}" y1="${fmt(start)}" x2="${fmt(center)}" y2="${fmt(end)}" ${strokeColor} stroke-width="${fmt(bw)}"/>`,
        );
      }
    }
    offset += bw;
  }
}

function renderResolvedTableBordersToSvg(segments: readonly RawTableBorderSegment[], out: string[]): void {
  if (segments.length === 0) return;

  // 按 (horizontal, snappedCoord) 分组并用一维事件扫描线消重重叠共享边
  const groups = new Map<string, RawTableBorderSegment[]>();
  for (const seg of segments) {
    if (seg.end <= seg.start + 0.05) continue;
    const key = `${seg.horizontal ? 'H' : 'V'}:${seg.coord}`;
    let arr = groups.get(key);
    if (!arr) {
      arr = [];
      groups.set(key, arr);
    }
    arr.push(seg);
  }

  for (const group of groups.values()) {
    if (group.length === 1) {
      const s = group[0];
      emitTableBorderEdgeLine(out, s.horizontal, s.rawCoord, s.start, s.end, s.edge);
      continue;
    }

    const coordsSet = new Set<number>();
    for (const s of group) {
      coordsSet.add(snapQuarterPx(s.start));
      coordsSet.add(snapQuarterPx(s.end));
    }
    const sortedStops = [...coordsSet].sort((a, b) => a - b);
    let pendingStart = 0;
    let pendingEnd = 0;
    let pendingEdge: TableBorderEdgeSpec | null = null;
    const rawCoord = group[0].rawCoord;
    const isHoriz = group[0].horizontal;

    for (let i = 0; i + 1 < sortedStops.length; i++) {
      const a = sortedStops[i];
      const b = sortedStops[i + 1];
      if (b - a <= 0.05) continue;
      const mid = (a + b) / 2;

      let winner: TableBorderEdgeSpec | null = null;
      for (const seg of group) {
        if (seg.start - 0.15 <= mid && mid <= seg.end + 0.15) {
          winner = winner ? compareBorderPriority(winner, seg.edge) : seg.edge;
        }
      }

      if (!winner || winner.style === 'none') {
        if (pendingEdge) {
          emitTableBorderEdgeLine(out, isHoriz, rawCoord, pendingStart, pendingEnd, pendingEdge);
          pendingEdge = null;
        }
        continue;
      }

      if (
        pendingEdge &&
        Math.abs(pendingEnd - a) <= 0.3 &&
        pendingEdge.style === winner.style &&
        pendingEdge.colorArgb === winner.colorArgb &&
        Math.abs(pendingEdge.thicknessPx - winner.thicknessPx) <= 0.05
      ) {
        pendingEnd = b;
      } else {
        if (pendingEdge) {
          emitTableBorderEdgeLine(out, isHoriz, rawCoord, pendingStart, pendingEnd, pendingEdge);
        }
        pendingStart = a;
        pendingEnd = b;
        pendingEdge = winner;
      }
    }

    if (pendingEdge) {
      emitTableBorderEdgeLine(out, isHoriz, rawCoord, pendingStart, pendingEnd, pendingEdge);
    }
  }
}

// ============================================================================
// 段落边框绘制辅助
// ============================================================================

function emitParagraphBorderEdge(
  out: string[],
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  edge: ParagraphBorderEdgeSpec,
): void {
  const stroke = strokeAttrFromArgb(edge.colorArgb);
  const w = Math.max(0.6, edge.widthPx);
  let dash = '';
  if (edge.style === 'dashed') {
    dash = ` stroke-dasharray="${fmt(w * 3.5)} ${fmt(w * 2)}"`;
  } else if (edge.style === 'dotted') {
    dash = ` stroke-dasharray="${fmt(w)} ${fmt(w * 1.8)}"`;
  }
  if (edge.style === 'double') {
    const dx = y1 === y2 ? 0 : w;
    const dy = x1 === x2 ? 0 : w;
    out.push(
      `<line x1="${fmt(x1 - dx)}" y1="${fmt(y1 - dy)}" x2="${fmt(x2 - dx)}" y2="${fmt(y2 - dy)}" ${stroke} stroke-width="${fmt(w)}"/>`,
    );
    out.push(
      `<line x1="${fmt(x1 + dx)}" y1="${fmt(y1 + dy)}" x2="${fmt(x2 + dx)}" y2="${fmt(y2 + dy)}" ${stroke} stroke-width="${fmt(w)}"/>`,
    );
  } else {
    out.push(
      `<line x1="${fmt(x1)}" y1="${fmt(y1)}" x2="${fmt(x2)}" y2="${fmt(y2)}" ${stroke} stroke-width="${fmt(w)}"${dash}/>`,
    );
  }
}

function renderParagraphDecorationsToSvg(paraBox: PlacedParagraphBox, bx: number, by: number, out: string[]): void {
  const rp = paraBox.node.readerProps;
  const w = paraBox.size.nf;
  const h = paraBox.size.Qd;
  if (w <= 0 || h < 0) return;

  if (rp.shadingArgb !== undefined && ((rp.shadingArgb >>> 24) & 0xff) > 0) {
    out.push(
      `<rect x="${fmt(bx)}" y="${fmt(by)}" width="${fmt(w)}" height="${fmt(Math.max(1, h))}" ${fillAttrFromArgb(rp.shadingArgb)}/>`,
    );
  }

  const b = rp.borders;
  if (!b) return;
  if (b.top && paraBox.startCp === 0) {
    const y = by - b.top.spacePx - b.top.widthPx / 2;
    emitParagraphBorderEdge(out, bx, y, bx + w, y, b.top);
  }
  if (b.bottom && paraBox.isEndOfParagraph) {
    const y = by + h + b.bottom.spacePx + b.bottom.widthPx / 2;
    emitParagraphBorderEdge(out, bx, y, bx + w, y, b.bottom);
  }
  if (b.left) {
    const x = bx - b.left.spacePx - b.left.widthPx / 2;
    emitParagraphBorderEdge(out, x, by, x, by + h, b.left);
  }
  if (b.right) {
    const x = bx + w + b.right.spacePx + b.right.widthPx / 2;
    emitParagraphBorderEdge(out, x, by, x, by + h, b.right);
  }
  if (b.bar) {
    const x = bx - 6;
    emitParagraphBorderEdge(out, x, by, x, by + h, b.bar);
  }
}

// ============================================================================
// 主渲染与 `DisplayLine` 物化入口
// ============================================================================

export function materializeAndRenderPages(options: {
  lineEngine: LineCoreEngine;
  model: WordWebDocumentModel;
  pages: readonly PlacedPageBox[];
  svgDir?: string | null;
}): MaterializeAndRenderResult {
  const { lineEngine, model, pages, svgDir } = options;
  if (svgDir) {
    fs.mkdirSync(svgDir, { recursive: true });
  }

  const inlineObjects = model.inlineObjects ?? {};
  const resources = model.resources ?? {};

  const t0 = performance.now();
  let totalLines = 0;
  let totalBodyLines = 0;
  let totalFootnoteLines = 0;
  let totalGlyphRuns = 0;
  let totalGlyphs = 0;
  const pagesReport: RenderedPageReport[] = [];
  const svgFiles: string[] = [];

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const pageBox = pages[pIdx];
    const pageW = pageBox.size.nf;
    const pageH = pageBox.size.Qd;
    const glyphPathDefs = new Map<string, string>();
    const extraSvgDefs: string[] = [];
    let defSeq = 1;

    const bgFloatingSvg: string[] = [];
    const mainContentSvg: string[] = [];
    const fgFloatingSvg: string[] = [];

    const pageFragments: RenderedFragmentReport[] = [];
    let pageLines = 0;
    let pageBodyLines = 0;
    let pageFootnoteLines = 0;

    const pageFieldCtx: PageDynamicFieldContext = {
      pageNumber: pageBox.pageNumber,
      pageNumberFormat: pageBox.pageNumberFormat,
      totalPages: pages.length,
    };

    const emitGlyphRun = (targetSvg: string[], cmd: Extract<LinePaintCommand, { kind: 'glyphRun' }>): void => {
      const n = Math.min(cmd.glyphIds.length, cmd.advancesUnits.length);
      if (n <= 0) return;
      const scale = cmd.fontSizeUnits / UNITS_PER_PX / GLYPH_PATH_EM_PX;
      let penXUnits = cmd.originXUnits;
      const baseYPx = cmd.originYUnits / UNITS_PER_PX;
      const fillAttr = fillAttrFromArgb(cmd.colorArgb);

      for (let i = 0; i < n; i++) {
        const gid = cmd.glyphIds[i];
        const pathD = lineEngine.getGlyphSvgPath(cmd.fontFaceKey, cmd.rasterArg, gid);
        if (pathD.length > 0) {
          const defId = `g_${cmd.fontFaceKey}_${gid}`;
          if (!glyphPathDefs.has(defId)) {
            glyphPathDefs.set(defId, pathD);
          }
          const penXPx = penXUnits / UNITS_PER_PX;
          targetSvg.push(
            `<use href="#${defId}" transform="translate(${fmt(penXPx)} ${fmt(baseYPx)}) scale(${fmt(scale)})" ${fillAttr}/>`,
          );
        }
        penXUnits += cmd.advancesUnits[i];
      }
    };

    /**
     * 渲染形状/文本框内部嵌有的 `BlockNode[]` 子故事（直接通过 `LineCoreEngine` 断行并输出矢量字形）。
     */
    const renderHostedTextBoxBlocks = (
      targetSvg: string[],
      blocks: readonly BlockNode[],
      boxX: number,
      boxY: number,
      boxW: number,
      boxH: number,
      verticalAlign: 0 | 1 | 2,
      clip: boolean,
    ): void => {
      // 第一遍：用 LineCoreEngine 快速测量框内段落行列表与总高
      interface HostedParaLayout {
        para: ParagraphNode;
        yOffset: number;
        widthPx: number;
        lines: Array<{
          startCp: number;
          endCp: number;
          u: number;
          v: number;
          ascentPx: number;
          lineHeightPx: number;
          isLastInPara: boolean;
          leftCutPx: number;
          rightCutPx: number;
        }>;
      }
      const hostedParas: HostedParaLayout[] = [];
      let cursorY = 0;

      const layoutNestedBlocks = (nested: readonly BlockNode[], availW: number): void => {
        for (const blk of nested) {
          if (blk.kind === ModelNodeKind.Paragraph) {
            cursorY += blk.readerProps.spaceBeforeAuto ? 0 : Math.min(8, blk.readerProps.spaceBeforePx);
            const session = lineEngine.createParagraphMeasureSession(blk, availW, null, pageFieldCtx);
            const pLines: HostedParaLayout['lines'] = [];
            let cp = 0;
            let pHeight = 0;
            while (cp < session.effectiveTotalCpCount) {
              const { origin, metrics } = session.formatLine(cp);
              pLines.push({
                startCp: metrics.startCp,
                endCp: metrics.endCp,
                u: origin.u,
                v: origin.v,
                ascentPx: metrics.ascentPx,
                lineHeightPx: metrics.lineHeightPx,
                isLastInPara: metrics.isParaEnd,
                leftCutPx: metrics.leftCutPx,
                rightCutPx: metrics.rightCutPx,
              });
              pHeight = origin.v + metrics.lineHeightPx;
              cp = metrics.endCp;
              if (metrics.isParaEnd) break;
            }
            hostedParas.push({
              para: blk,
              yOffset: cursorY,
              widthPx: availW,
              lines: pLines,
            });
            cursorY += pHeight + (blk.readerProps.spaceAfterAuto ? 0 : Math.min(8, blk.readerProps.spaceAfterPx));
          } else if (blk.kind === ModelNodeKind.Table) {
            for (const rw of blk.rows) {
              for (const cl of rw.cells) {
                if (!cl.isGhost) layoutNestedBlocks(cl.children, availW);
              }
            }
          }
        }
      };

      layoutNestedBlocks(blocks, Math.max(8, boxW));
      const extraY =
        verticalAlign === 1
          ? Math.max(0, boxH - cursorY)
          : verticalAlign === 2
            ? Math.max(0, (boxH - cursorY) / 2)
            : 0;

      const innerOut: string[] = [];
      for (const hp of hostedParas) {
        const py = boxY + extraY + hp.yOffset;
        for (const ln of hp.lines) {
          const placedLine = {
            origin: { u: ln.u, v: ln.v },
            startCp: ln.startCp,
            endCp: ln.endCp,
            ascentPx: ln.ascentPx,
            lineHeightPx: ln.lineHeightPx,
            trailingTrimPx: 0,
            isLastInPara: ln.isLastInPara,
            isManualBreak: false,
            manualBreakKind: 0,
            leftCutPx: ln.leftCutPx,
            rightCutPx: ln.rightCutPx,
          };
          const cmds = lineEngine.renderPlacedLine(
            hp.para,
            placedLine,
            hp.widthPx,
            boxX + ln.u,
            py + ln.v + ln.ascentPx,
            pageFieldCtx,
          );
          pageLines++;
          totalLines++;
          for (const cmd of cmds) {
            if (cmd.kind === 'glyphRun') {
              totalGlyphRuns++;
              totalGlyphs += cmd.glyphIds.length;
              if (svgDir) emitGlyphRun(innerOut, cmd);
            } else if (svgDir && cmd.kind === 'underline') {
              innerOut.push(
                `<rect x="${fmt(cmd.xUnits / UNITS_PER_PX)}" y="${fmt(cmd.yUnits / UNITS_PER_PX)}" width="${fmt(Math.max(0.5, cmd.widthUnits / UNITS_PER_PX))}" height="${fmt(Math.max(0.75, cmd.thicknessUnits / UNITS_PER_PX))}" ${fillAttrFromArgb(cmd.colorArgb)}/>`,
              );
            } else if (svgDir && cmd.kind === 'strikethrough') {
              innerOut.push(
                `<rect x="${fmt(cmd.xUnits / UNITS_PER_PX)}" y="${fmt(cmd.yUnits / UNITS_PER_PX)}" width="${fmt(Math.max(0.5, cmd.widthUnits / UNITS_PER_PX))}" height="${fmt(Math.max(0.75, cmd.thicknessUnits / UNITS_PER_PX))}" ${fillAttrFromArgb(cmd.colorArgb)}/>`,
              );
            }
          }
        }
      }

      if (!svgDir || innerOut.length === 0) return;
      if (clip) {
        const clipId = `tb_clip_${defSeq++}`;
        extraSvgDefs.push(
          `<clipPath id="${clipId}"><rect x="${fmt(boxX)}" y="${fmt(boxY)}" width="${fmt(boxW)}" height="${fmt(boxH)}"/></clipPath>`,
        );
        targetSvg.push(`<g clip-path="url(#${clipId})">${innerOut.join('')}</g>`);
      } else {
        targetSvg.push(...innerOut);
      }
    };

    const resolveVectorFillAttr = (fill: VectorFillSpec | undefined): string => {
      if (!fill) return 'fill="none"';
      if (fill.kind === 'solid') {
        return fillAttrFromArgb(fill.colorArgb);
      }
      if (fill.kind === 'linear' || fill.kind === 'radial') {
        const gradId = `grad_${defSeq++}`;
        const stopsXml = fill.stops
          .map((s) => {
            const { hex, opacity } = argbToCssColor(s.colorArgb);
            return `<stop offset="${fmt(s.offset * 100)}%" stop-color="${hex}" stop-opacity="${opacity}"/>`;
          })
          .join('');
        if (fill.kind === 'radial') {
          extraSvgDefs.push(`<radialGradient id="${gradId}" cx="50%" cy="50%" r="60%">${stopsXml}</radialGradient>`);
        } else {
          const rad = ((fill.angleDeg ?? 0) * Math.PI) / 180;
          const x1 = 50 - Math.cos(rad) * 50;
          const y1 = 50 - Math.sin(rad) * 50;
          const x2 = 50 + Math.cos(rad) * 50;
          const y2 = 50 + Math.sin(rad) * 50;
          extraSvgDefs.push(
            `<linearGradient id="${gradId}" x1="${fmt(x1)}%" y1="${fmt(y1)}%" x2="${fmt(x2)}%" y2="${fmt(y2)}%">${stopsXml}</linearGradient>`,
          );
        }
        return `fill="url(#${gradId})"`;
      }
      return 'fill="none"';
    };

    const resolveVectorStrokeAttr = (stroke: VectorStrokeSpec | undefined): string => {
      if (!stroke || stroke.widthPx <= 0) return '';
      const parts = [
        strokeAttrFromArgb(stroke.colorArgb),
        `stroke-width="${fmt(stroke.widthPx)}"`,
      ];
      if (stroke.cap) parts.push(`stroke-linecap="${stroke.cap}"`);
      if (stroke.join) parts.push(`stroke-linejoin="${stroke.join}"`);
      if (stroke.dashArrayPx && stroke.dashArrayPx.length > 0) {
        parts.push(`stroke-dasharray="${stroke.dashArrayPx.map(fmt).join(' ')}"`);
      }
      return parts.join(' ');
    };

    const renderVectorScene = (
      targetSvg: string[],
      scene: VectorSceneSpec,
      x: number,
      y: number,
      w: number,
      h: number,
    ): void => {
      const sx = scene.widthPx > 0 ? w / scene.widthPx : 1;
      const sy = scene.heightPx > 0 ? h / scene.heightPx : 1;
      const sceneGroup: string[] = [];

      for (const item of scene.items) {
        if (item.kind === 'path') {
          if (svgDir) {
            const fillAttr = resolveVectorFillAttr(item.fill);
            const strokeAttr = resolveVectorStrokeAttr(item.stroke);
            const ruleAttr = item.fillRule === 'evenodd' ? ' fill-rule="evenodd"' : '';
            const opAttr = item.opacity !== undefined && item.opacity < 0.999 ? ` opacity="${fmt(item.opacity)}"` : '';
            sceneGroup.push(`<path d="${item.d}" ${fillAttr} ${strokeAttr}${ruleAttr}${opAttr}/>`);
          }
        } else if (item.kind === 'picture') {
          if (svgDir) {
            const res = resources[item.resourceKey];
            if (res?.dataUri) {
              const b = item.boundsPx;
              let clipAttr = '';
              if (item.clipD) {
                const cid = `pic_clip_${defSeq++}`;
                extraSvgDefs.push(`<clipPath id="${cid}"><path d="${item.clipD}"/></clipPath>`);
                clipAttr = ` clip-path="url(#${cid})"`;
              }
              const opAttr = item.opacity !== undefined && item.opacity < 0.999 ? ` opacity="${fmt(item.opacity)}"` : '';
              sceneGroup.push(
                `<image x="${fmt(b.x)}" y="${fmt(b.y)}" width="${fmt(b.width)}" height="${fmt(b.height)}" href="${res.dataUri}" preserveAspectRatio="none"${clipAttr}${opAttr}/>`,
              );
              if (item.stroke && item.clipD) {
                sceneGroup.push(`<path d="${item.clipD}" fill="none" ${resolveVectorStrokeAttr(item.stroke)}/>`);
              }
            }
          }
        } else if (item.kind === 'label') {
          if (svgDir) {
            const { hex, opacity } = argbToCssColor(item.colorArgb);
            const weight = item.bold ? ' font-weight="700"' : '';
            const style = item.italic ? ' font-style="italic"' : '';
            const op = opacity < 0.999 ? ` fill-opacity="${opacity}"` : '';
            const rot = item.rotationDeg
              ? ` transform="rotate(${fmt(item.rotationDeg)} ${fmt(item.xPx)} ${fmt(item.yPx)})"`
              : '';
            sceneGroup.push(
              `<text x="${fmt(item.xPx)}" y="${fmt(item.yPx)}" font-family="${escapeXml(item.fontFamily)}, sans-serif" font-size="${fmt(item.fontSizePx)}" fill="${hex}"${op}${weight}${style}${rot}>${escapeXml(item.text)}</text>`,
            );
          }
        } else if (item.kind === 'textbox') {
          const b = item.boundsPx;
          renderHostedTextBoxBlocks(
            sceneGroup,
            item.blocks,
            b.x,
            b.y,
            b.width,
            b.height,
            item.verticalAlign,
            item.clip,
          );
        }
      }

      if (svgDir && sceneGroup.length > 0) {
        const needsScale = Math.abs(sx - 1) > 1e-3 || Math.abs(sy - 1) > 1e-3;
        const tf = needsScale
          ? `translate(${fmt(x)} ${fmt(y)}) scale(${fmt(sx)} ${fmt(sy)})`
          : `translate(${fmt(x)} ${fmt(y)})`;
        targetSvg.push(`<g transform="${tf}">${sceneGroup.join('\n')}</g>`);
      }
    };

    const renderObjectOrGraphicToSvg = (
      targetSvg: string[],
      x: number,
      y: number,
      w: number,
      h: number,
      obj: InlineObjectRecord | FloatingGraphicNode,
    ): void => {
      if ('kind' in obj && obj.kind === 'separatorRule') {
        if (svgDir) {
          const ruleY = y + h / 2;
          targetSvg.push(
            `<line x1="${fmt(x)}" y1="${fmt(ruleY)}" x2="${fmt(x + w)}" y2="${fmt(ruleY)}" stroke="#1e293b" stroke-width="0.75"/>`,
          );
        }
        return;
      }

      if (obj.vectorScene && obj.vectorScene.items.length > 0) {
        renderVectorScene(targetSvg, obj.vectorScene, x, y, w, h);
        return;
      }

      if (!svgDir) return;
      const res: MediaResourceRecord | undefined = obj.resourceKey ? resources[obj.resourceKey] : undefined;
      if (res?.dataUri) {
        targetSvg.push(
          `<image x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}" href="${res.dataUri}" preserveAspectRatio="none"/>`,
        );
        return;
      }

      const kindStr = typeof obj.kind === 'string' ? obj.kind : 'graphic';
      const isChart = kindStr === 'chart';
      const bg = isChart ? '#f8fafc' : '#f1f5f9';
      const border = isChart ? '#64748b' : '#94a3b8';
      const label = escapeXml(obj.label ?? (isChart ? 'Chart' : 'Graphic'));
      targetSvg.push(
        `<g>` +
          `<rect x="${fmt(x)}" y="${fmt(y)}" width="${fmt(w)}" height="${fmt(h)}" rx="2" fill="${bg}" stroke="${border}" stroke-width="0.8" stroke-dasharray="3 2"/>` +
          `<text x="${fmt(x + w / 2)}" y="${fmt(y + h / 2 + 4)}" text-anchor="middle" font-family="sans-serif" font-size="10" fill="#475569">${label} (${Math.round(w)}×${Math.round(h)})</text>` +
          `</g>`,
      );
    };

    /**
     * 渲染单张已分页表格：先涂整表与单元格底纹，再递归渲染格内文本，最后用扫描线绘制无重影的复合边框与斜线。
     */
    const renderPlacedTable = (
      tableBox: PlacedTableBox,
      tx: number,
      ty: number,
      storyTag: RenderedFragmentReport['story'],
    ): void => {
      const tblNode = tableBox.node;
      if (svgDir && tblNode.shadingArgb !== undefined && tableBox.size.nf > 0 && tableBox.size.Qd > 0) {
        mainContentSvg.push(
          `<rect x="${fmt(tx)}" y="${fmt(ty)}" width="${fmt(tableBox.size.nf)}" height="${fmt(tableBox.size.Qd)}" ${fillAttrFromArgb(tblNode.shadingArgb)}/>`,
        );
      }

      const borderSegments: RawTableBorderSegment[] = [];
      const diagonalLinesSvg: string[] = [];
      const hasMorePagesBelow = tableBox.outgoingBreak !== null;

      for (let rIdx = 0; rIdx < tableBox.children.length; rIdx++) {
        const rowEdge = tableBox.children[rIdx];
        const rowBox: PlacedTableRowBox = rowEdge.box;
        const rx = tx + rowEdge.position.u;
        const ry = ty + rowEdge.position.v;
        const isBottomRowOnPage = rIdx === tableBox.children.length - 1;

        for (const cellEdge of rowBox.children) {
          const cellBox: PlacedTableCellBox = cellEdge.box;
          if (cellBox.isGhost) continue;
          const cx = rx + cellEdge.position.u;
          const cy = ry + cellEdge.position.v;
          const cw = cellBox.size.nf;
          const ch = cellBox.size.Qd;

          if (svgDir && cw > 0 && ch > 0) {
            if (cellBox.node.shadingArgb !== undefined) {
              mainContentSvg.push(
                `<rect x="${fmt(cx)}" y="${fmt(cy)}" width="${fmt(cw)}" height="${fmt(ch)}" ${fillAttrFromArgb(cellBox.node.shadingArgb)}/>`,
              );
            }

            const cb = cellBox.node.borders;
            if (cb) {
              const topEdge = rIdx === 0 && rowBox.isRepeatedHeader ? (cb.outerTop ?? cb.top) : cb.top;
              const bottomEdge =
                isBottomRowOnPage && hasMorePagesBelow
                  ? (cb.outerBottom ?? cb.bottom ?? cb.insideH)
                  : cb.bottom;

              if (topEdge && topEdge.style !== 'none') {
                borderSegments.push({
                  horizontal: true,
                  coord: snapQuarterPx(cy),
                  rawCoord: cy,
                  start: cx,
                  end: cx + cw,
                  edge: topEdge,
                });
              }
              if (bottomEdge && bottomEdge.style !== 'none') {
                borderSegments.push({
                  horizontal: true,
                  coord: snapQuarterPx(cy + ch),
                  rawCoord: cy + ch,
                  start: cx,
                  end: cx + cw,
                  edge: bottomEdge,
                });
              }
              if (cb.left && cb.left.style !== 'none') {
                borderSegments.push({
                  horizontal: false,
                  coord: snapQuarterPx(cx),
                  rawCoord: cx,
                  start: cy,
                  end: cy + ch,
                  edge: cb.left,
                });
              }
              if (cb.right && cb.right.style !== 'none') {
                borderSegments.push({
                  horizontal: false,
                  coord: snapQuarterPx(cx + cw),
                  rawCoord: cx + cw,
                  start: cy,
                  end: cy + ch,
                  edge: cb.right,
                });
              }
              if (cb.tl2br && cb.tl2br.style !== 'none') {
                diagonalLinesSvg.push(
                  `<line x1="${fmt(cx)}" y1="${fmt(cy)}" x2="${fmt(cx + cw)}" y2="${fmt(cy + ch)}" ${strokeAttrFromArgb(cb.tl2br.colorArgb)} stroke-width="${fmt(cb.tl2br.widthPx)}"/>`,
                );
              }
              if (cb.tr2bl && cb.tr2bl.style !== 'none') {
                diagonalLinesSvg.push(
                  `<line x1="${fmt(cx + cw)}" y1="${fmt(cy)}" x2="${fmt(cx)}" y2="${fmt(cy + ch)}" ${strokeAttrFromArgb(cb.tr2bl.colorArgb)} stroke-width="${fmt(cb.tr2bl.widthPx)}"/>`,
                );
              }
            }
          }

          walkEdges(cellBox.children, cx, cy, storyTag);
        }
      }

      if (svgDir) {
        renderResolvedTableBordersToSvg(borderSegments, mainContentSvg);
        mainContentSvg.push(...diagonalLinesSvg);
      }
    };

    /**
     * 绘制段落行内字符高亮/底纹（`highlightArgb` / `shadingArgb`）与双线/点线装饰。
     */
    const collectParagraphRunBackgroundSpans = (
      para: ParagraphNode,
    ): Array<{ cpStart: number; cpEnd: number; colorArgb: number }> => {
      const spans: Array<{ cpStart: number; cpEnd: number; colorArgb: number }> = [];
      let cp = 0;
      for (const run of para.lineProps.runs) {
        const len = run.kind === 0 ? run.text.length : 1;
        const bg = run.style.highlightArgb ?? run.style.shadingArgb;
        if (bg !== undefined && ((bg >>> 24) & 0xff) > 0 && len > 0) {
          spans.push({ cpStart: cp, cpEnd: cp + len, colorArgb: bg });
        }
        cp += len;
      }
      return spans;
    };

    const walkEdges = (
      edges: readonly BoxEdge[],
      originX: number,
      originY: number,
      storyTag: RenderedFragmentReport['story'],
    ): void => {
      for (const edge of edges) {
        const box = edge.box;
        const bx = originX + edge.position.u;
        const by = originY + edge.position.v;

        switch (box.kind) {
          case PlacedBoxKind.Header:
          case PlacedBoxKind.Footer:
            walkEdges(box.children, bx, by, 'headerFooter');
            break;

          case PlacedBoxKind.FootnoteContainer:
          case PlacedBoxKind.FootnoteColumn:
          case PlacedBoxKind.FootnoteItem:
            walkEdges(box.children, bx, by, 'footnote');
            break;

          case PlacedBoxKind.Section:
          case PlacedBoxKind.Track:
            walkEdges(box.children, bx, by, storyTag);
            break;

          case PlacedBoxKind.Table:
            renderPlacedTable(box, bx, by, storyTag);
            break;

          case PlacedBoxKind.TableRow:
          case PlacedBoxKind.TableCell:
            walkEdges(box.children, bx, by, storyTag);
            break;

          case PlacedBoxKind.FloatingGraphic: {
            const target = box.node.behindText ? bgFloatingSvg : fgFloatingSvg;
            renderObjectOrGraphicToSvg(target, bx, by, box.size.nf, box.size.Qd, box.node);
            break;
          }

          case PlacedBoxKind.Paragraph: {
            if (svgDir) {
              renderParagraphDecorationsToSvg(box, bx, by, mainContentSvg);
            }

            const runBgSpans = svgDir ? collectParagraphRunBackgroundSpans(box.node) : [];
            const linesReport: RenderedLineReport[] = [];
            const effFieldCtx: PageDynamicFieldContext = {
              ...box.fieldContext,
              totalPages: pages.length,
            };

            for (const line of box.lines) {
              pageLines++;
              totalLines++;
              if (storyTag === 'body') {
                pageBodyLines++;
                totalBodyLines++;
              } else if (storyTag === 'footnote') {
                pageFootnoteLines++;
                totalFootnoteLines++;
              }

              const lineX = bx + line.origin.u;
              const lineTopY = by + line.origin.v;
              const baselineY = lineTopY + line.ascentPx;

              // 左页边距行号绘制
              if (svgDir && line.lineNumber !== undefined) {
                mainContentSvg.push(
                  `<text x="${fmt(Math.max(12, bx - 12))}" y="${fmt(baselineY)}" text-anchor="end" font-family="sans-serif" font-size="9" fill="#64748b">${line.lineNumber}</text>`,
                );
              }

              // 字符级高亮/底纹背景块绘制
              if (svgDir && runBgSpans.length > 0) {
                for (const sp of runBgSpans) {
                  const s0 = Math.max(line.startCp, sp.cpStart);
                  const s1 = Math.min(line.endCp, sp.cpEnd);
                  if (s0 >= s1) continue;
                  const firstCell = lineEngine.queryParagraphCpBounds(box, s0);
                  const lastCell = lineEngine.queryParagraphCpBounds(box, Math.max(s0, s1 - 1));
                  if (firstCell && lastCell) {
                    const hx = bx + firstCell.boundsInParaPx.x;
                    const hw = Math.max(
                      2,
                      lastCell.boundsInParaPx.x + lastCell.boundsInParaPx.width - firstCell.boundsInParaPx.x,
                    );
                    mainContentSvg.push(
                      `<rect x="${fmt(hx)}" y="${fmt(lineTopY)}" width="${fmt(hw)}" height="${fmt(line.lineHeightPx)}" ${fillAttrFromArgb(sp.colorArgb)}/>`,
                    );
                  }
                }
              }

              const cmds = lineEngine.renderPlacedLine(
                box.node,
                line,
                box.size.nf,
                lineX,
                baselineY,
                effFieldCtx,
              );

              let lineGlyphCount = 0;
              for (const cmd of cmds) {
                if (cmd.kind === 'glyphRun') {
                  totalGlyphRuns++;
                  lineGlyphCount += cmd.glyphIds.length;
                  totalGlyphs += cmd.glyphIds.length;
                  if (svgDir) {
                    emitGlyphRun(mainContentSvg, cmd);
                  }
                } else if (svgDir && cmd.kind === 'underline') {
                  const ux = cmd.xUnits / UNITS_PER_PX;
                  const uy = cmd.yUnits / UNITS_PER_PX;
                  const uw = Math.max(0.5, cmd.widthUnits / UNITS_PER_PX);
                  const uh = Math.max(0.75, cmd.thicknessUnits / UNITS_PER_PX);
                  mainContentSvg.push(
                    `<rect x="${fmt(ux)}" y="${fmt(uy)}" width="${fmt(uw)}" height="${fmt(uh)}" ${fillAttrFromArgb(cmd.colorArgb)}/>`,
                  );
                } else if (svgDir && cmd.kind === 'strikethrough') {
                  const sx = cmd.xUnits / UNITS_PER_PX;
                  const sy = cmd.yUnits / UNITS_PER_PX;
                  const sw = Math.max(0.5, cmd.widthUnits / UNITS_PER_PX);
                  const sh = Math.max(0.75, cmd.thicknessUnits / UNITS_PER_PX);
                  mainContentSvg.push(
                    `<rect x="${fmt(sx)}" y="${fmt(sy)}" width="${fmt(sw)}" height="${fmt(sh)}" ${fillAttrFromArgb(cmd.colorArgb)}/>`,
                  );
                } else if (cmd.kind === 'image') {
                  const objMeta: InlineObjectRecord = inlineObjects[String(cmd.imageId)] ?? {
                    imageId: cmd.imageId,
                    kind: 'object',
                    widthPx: cmd.widthUnits / UNITS_PER_PX,
                    heightPx: cmd.heightUnits / UNITS_PER_PX,
                    label: `Obj#${cmd.imageId}`,
                  };
                  renderObjectOrGraphicToSvg(
                    mainContentSvg,
                    cmd.xUnits / UNITS_PER_PX,
                    cmd.yUnits / UNITS_PER_PX,
                    cmd.widthUnits / UNITS_PER_PX,
                    cmd.heightUnits / UNITS_PER_PX,
                    objMeta,
                  );
                }
              }

              linesReport.push({
                cp: [line.startCp, line.endCp],
                xPx: Number(lineX.toFixed(3)),
                yPx: Number(lineTopY.toFixed(3)),
                baselineYPx: Number(baselineY.toFixed(3)),
                heightPx: Number(line.lineHeightPx.toFixed(3)),
                glyphs: lineGlyphCount,
                ...(line.lineNumber !== undefined ? { lineNumber: line.lineNumber } : {}),
              });
            }

            pageFragments.push({
              nodeId: box.node.id,
              sourceId: box.node.sourceId,
              story: storyTag,
              cp: [box.startCp, box.endCp],
              rectPx: [
                Number(bx.toFixed(3)),
                Number(by.toFixed(3)),
                Number(box.size.nf.toFixed(3)),
                Number(box.size.Qd.toFixed(3)),
              ],
              lineCount: linesReport.length,
              lines: linesReport,
            });
            break;
          }
        }
      }
    };

    walkEdges(pageBox.children, 0, 0, 'body');

    if (svgDir) {
      const glyphDefsXml = Array.from(glyphPathDefs.entries())
        .map(([id, d]) => `<path id="${id}" d="${d}"/>`)
        .join('');
      const allDefsContent = `${extraSvgDefs.join('')}${glyphDefsXml}`;
      const defsBlock = allDefsContent.length > 0 ? `<defs>${allDefsContent}</defs>\n` : '';

      const svgDoc =
        `<?xml version="1.0" encoding="UTF-8"?>\n` +
        `<svg xmlns="http://www.w3.org/2000/svg" width="${fmt(pageW)}" height="${fmt(pageH)}" viewBox="0 0 ${fmt(pageW)} ${fmt(pageH)}">\n` +
        `<rect x="0" y="0" width="${fmt(pageW)}" height="${fmt(pageH)}" fill="#ffffff"/>\n` +
        defsBlock +
        (bgFloatingSvg.length > 0 ? `${bgFloatingSvg.join('\n')}\n` : '') +
        `${mainContentSvg.join('\n')}\n` +
        (fgFloatingSvg.length > 0 ? `${fgFloatingSvg.join('\n')}\n` : '') +
        `</svg>\n`;

      const svgFile = path.join(svgDir, `page-${String(pIdx + 1).padStart(3, '0')}.svg`);
      fs.writeFileSync(svgFile, svgDoc);
      svgFiles.push(svgFile);
    }

    pagesReport.push({
      pageNumber: pIdx + 1,
      logicalPageNumber: pageBox.pageNumber,
      widthPx: Number(pageW.toFixed(3)),
      heightPx: Number(pageH.toFixed(3)),
      lines: pageLines,
      bodyLines: pageBodyLines,
      footnoteLines: pageFootnoteLines,
      fragmentsCount: pageFragments.length,
      fragments: pageFragments,
    });
  }

  const displayRenderUs = Math.round((performance.now() - t0) * 1000);
  return {
    displayRenderUs,
    totalLines,
    totalBodyLines,
    totalFootnoteLines,
    totalGlyphRuns,
    totalGlyphs,
    pagesReport,
    svgFiles,
  };
}
