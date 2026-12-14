/**
 * PowerPoint Web `Gc2Chart` 矢量播放器 (`SceneGraph` 解码 + `SvgChartRenderer` SVG 输出，纯 TypeScript 实现)。
 *
 * 严格遵循 `ppteditds.gc2chart.js [17011]/[14151]/[85846]/[14810]/[62544]`：
 * - 级联 `FormatStack`（每进入元素/BeginGeometry 压栈，EndGeometry 弹栈）
 * - `GeometryOperation 0..8` 流式解码（`BeginPath`, `BeginFigure`, `AddLines`, `AddBeziers`, `EndFigure`）
 * - `MasterBegin(100) / MasterEnd(101) / Instance2D(102)` 散点/折线标记实例复用
 * - Linear/Radial 渐变定义与零包围盒细线 L-jog 修复（`nXp`）
 * - `LinesText` 多片段精确定位矢量文字输出
 */

import type { ChartSceneElement, ChartSceneFormat, ChartSceneGraph } from './model-schema.ts';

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

interface ResolvedFormat {
  fill?: ChartSceneFormat['fill'];
  line?: ChartSceneFormat['line'];
  text?: ChartSceneFormat['text'];
  clipRectIndex: number;
}

class FormatStack {
  private readonly stack: ChartSceneFormat[] = [];

  push(fmt?: ChartSceneFormat): void {
    this.stack.push(fmt ?? {});
  }

  pop(): void {
    this.stack.pop();
  }

  resolve(): ResolvedFormat {
    let fill: ChartSceneFormat['fill'] | undefined;
    let line: ChartSceneFormat['line'] | undefined;
    let text: ChartSceneFormat['text'] | undefined;
    let clipRectIndex = -1;

    for (let i = this.stack.length - 1; i >= 0; i--) {
      const f = this.stack[i];
      if (fill === undefined && f.fill !== undefined) fill = f.fill;
      if (line === undefined && f.line !== undefined) line = f.line;
      if (text === undefined && f.text !== undefined) text = f.text;
      if (clipRectIndex === -1 && f.clipRectIndex !== undefined) clipRectIndex = f.clipRectIndex;
    }
    return { fill, line, text, clipRectIndex };
  }
}

export interface RenderedChartResult {
  svgFragment: string;
  pathCount: number;
  labelCount: number;
}

export function renderChartSceneGraphToSvg(
  sceneGraph: ChartSceneGraph,
  chartUid: string,
): RenderedChartResult {
  const defs: string[] = [];
  const body: string[] = [];
  const clipRects = sceneGraph.clipRects ?? [];
  let gradCounter = 0;
  let pathCount = 0;
  let labelCount = 0;

  for (let i = 0; i < clipRects.length; i++) {
    const r = clipRects[i];
    const w = Math.max(0, r.right - r.left);
    const h = Math.max(0, r.bottom - r.top);
    defs.push(
      `<clipPath id="${chartUid}_clip_${i}"><rect x="${fmt(r.left)}" y="${fmt(r.top)}" width="${fmt(w)}" height="${fmt(h)}"/></clipPath>`,
    );
  }

  const resolveSvgFill = (fill: ChartSceneFormat['fill'] | undefined): string => {
    if (!fill) return 'none';
    if ('color' in fill) return fill.color;
    if ('pattern' in fill) return fill.foregroundColor;
    if ('shade' in fill && fill.stops.length > 0) {
      const gid = `${chartUid}_grad_${gradCounter++}`;
      const stopsXml = fill.stops
        .map((st) => `<stop offset="${(st.pos * 100).toFixed(1)}%" stop-color="${st.color}"/>`)
        .join('');
      if ('center' in fill.shade && fill.shade.center) {
        defs.push(
          `<radialGradient id="${gid}" cx="${fill.shade.center.x}" cy="${fill.shade.center.y}" r="0.7">${stopsXml}</radialGradient>`,
        );
      } else {
        const angle = ('angle' in fill.shade ? (fill.shade.angle ?? 0) : 0) + 180;
        const rad = (angle * Math.PI) / 180;
        const x1 = 0.5 - 0.5 * Math.cos(rad);
        const y1 = 0.5 - 0.5 * Math.sin(rad);
        const x2 = 0.5 + 0.5 * Math.cos(rad);
        const y2 = 0.5 + 0.5 * Math.sin(rad);
        defs.push(
          `<linearGradient id="${gid}" x1="${fmt(x1)}" y1="${fmt(y1)}" x2="${fmt(x2)}" y2="${fmt(y2)}">${stopsXml}</linearGradient>`,
        );
      }
      return `url(#${gid})`;
    }
    return 'none';
  };

  let masterOps: ChartSceneElement['geometry'] = [];
  let recordingMaster = false;

  const renderElement = (el: ChartSceneElement, fmtStack: FormatStack, parentClip: number): void => {
    fmtStack.push(el.format);
    const resolvedTop = fmtStack.resolve();
    const activeClip = resolvedTop.clipRectIndex >= 0 ? resolvedTop.clipRectIndex : parentClip;

    const emitGeometryOps = (ops: readonly NonNullable<ChartSceneElement['geometry']>[number][], offsetX = 0, offsetY = 0) => {
      let currentFillRule: 'evenodd' | 'nonzero' = 'evenodd';
      let currentPathParts: string[] = [];
      let currentFilled = false;

      const flushBatch = () => {
        if (currentPathParts.length === 0) return;
        const f = fmtStack.resolve();
        const fillAttr = currentFilled ? resolveSvgFill(f.fill) : 'none';
        let strokeAttr = 'none';
        let strokeWidthAttr = '';
        let dashAttr = '';
        let capAttr = '';
        let joinAttr = '';

        if (f.line && (f.line.thickness ?? 1) > 0) {
          strokeAttr = resolveSvgFill(f.line.fill ?? { color: '#595959' });
          strokeWidthAttr = ` stroke-width="${fmt(f.line.thickness ?? 1)}"`;
          if (f.line.dashPatternPx && f.line.dashPatternPx.length > 0) {
            dashAttr = ` stroke-dasharray="${f.line.dashPatternPx.map((d) => fmt(d)).join(' ')}"`;
          }
          if (f.line.capType === 1) capAttr = ' stroke-linecap="square"';
          else if (f.line.capType === 2) capAttr = ' stroke-linecap="round"';
          if (f.line.joinType === 1) joinAttr = ' stroke-linejoin="bevel"';
          else if (f.line.joinType === 2) joinAttr = ' stroke-linejoin="miter"';
        }

        const clipId = f.clipRectIndex >= 0 ? f.clipRectIndex : activeClip;
        const clipAttr = clipId >= 0 ? ` clip-path="url(#${chartUid}_clip_${clipId})"` : '';
        body.push(
          `<path d="${currentPathParts.join(' ')}" fill="${fillAttr}" fill-rule="${currentFillRule}" stroke="${strokeAttr}"${strokeWidthAttr}${dashAttr}${capAttr}${joinAttr}${clipAttr}/>`,
        );
        pathCount++;
        currentPathParts = [];
      };

      for (const op of ops) {
        if (op.op === 8) {
          if (op.escape === 100) {
            recordingMaster = true;
            masterOps = [];
            continue;
          }
          if (op.escape === 101) {
            recordingMaster = false;
            continue;
          }
          if (op.escape === 102 && op.data && typeof op.data === 'object') {
            const pt = op.data as { x: number; y: number };
            if (masterOps && masterOps.length > 0) {
              emitGeometryOps(masterOps, pt.x, pt.y);
            }
            continue;
          }
          continue;
        }
        if (recordingMaster) {
          (masterOps as unknown[]).push(op);
          continue;
        }

        switch (op.op) {
          case 0:
            fmtStack.push(op.format);
            break;
          case 1:
            flushBatch();
            fmtStack.pop();
            break;
          case 2:
            currentFillRule = op.fillMode === 1 ? 'nonzero' : 'evenodd';
            break;
          case 3:
            flushBatch();
            break;
          case 4: {
            const wantFill = Boolean(op.filled);
            if (currentPathParts.length > 0 && wantFill !== currentFilled) {
              flushBatch();
            }
            currentFilled = wantFill;
            const sp = op.startPoint ?? { x: 0, y: 0 };
            currentPathParts.push(`M${fmt(sp.x + offsetX)} ${fmt(sp.y + offsetY)}`);
            break;
          }
          case 5:
            if (op.closed) currentPathParts.push('Z');
            break;
          case 6:
            for (const p of op.points ?? []) {
              currentPathParts.push(`L${fmt(p.x + offsetX)} ${fmt(p.y + offsetY)}`);
            }
            break;
          case 7: {
            const pts = op.points ?? [];
            for (let k = 0; k + 2 < pts.length; k += 3) {
              const p1 = pts[k];
              const p2 = pts[k + 1];
              const p3 = pts[k + 2];
              currentPathParts.push(
                `C${fmt(p1.x + offsetX)} ${fmt(p1.y + offsetY)} ${fmt(p2.x + offsetX)} ${fmt(p2.y + offsetY)} ${fmt(p3.x + offsetX)} ${fmt(p3.y + offsetY)}`,
              );
            }
            break;
          }
        }
      }
      flushBatch();
    };

    if (el.geometry && el.geometry.length > 0) {
      emitGeometryOps(el.geometry);
    }

    if (el.text) {
      const t = el.text;
      const loc = t.location ?? { x: 0, y: 0 };
      const rot = t.angle ? ` rotate(${fmt(t.angle)})` : '';
      const clipAttr = activeClip >= 0 ? ` clip-path="url(#${chartUid}_clip_${activeClip})"` : '';
      const inner: string[] = [];
      let yOffset = 0;
      for (const ln of t.lines ?? []) {
        const tspans: string[] = [];
        let maxBaseline = 0;
        for (const run of ln.runs ?? []) {
          maxBaseline = Math.max(maxBaseline, run.baseline ?? 0);
          const subText = (t.text ?? '').slice(run.start, run.start + run.length);
          const rf = run.format ?? resolvedTop.text ?? {};
          const fillCol = rf.fill && 'color' in rf.fill ? rf.fill.color : '#595959';
          const fam = escXml(rf.faceName || 'Arial');
          const size = fmt(rf.pixelSize ?? 12);
          const weight = rf.weight ?? 400;
          const fontStyle = rf.style === 2 ? 'italic' : 'normal';
          tspans.push(
            `<tspan font-family="${fam}" font-size="${size}px" font-weight="${weight}" font-style="${fontStyle}" fill="${fillCol}">${escXml(subText)}</tspan>`,
          );
        }
        if (tspans.length > 0) {
          inner.push(`<text x="0" y="${fmt(yOffset + maxBaseline)}" xml:space="preserve">${tspans.join('')}</text>`);
          labelCount++;
        }
        yOffset += ln.height ?? 0;
      }
      if (inner.length > 0) {
        body.push(`<g transform="translate(${fmt(loc.x)},${fmt(loc.y)})${rot}"${clipAttr}>${inner.join('')}</g>`);
      }
    }

    for (const child of el.children ?? []) {
      renderElement(child, fmtStack, activeClip);
    }
    fmtStack.pop();
  };

  renderElement(sceneGraph.root, new FormatStack(), -1);
  return {
    svgFragment: `<defs>${defs.join('')}</defs>${body.join('')}`,
    pathCount,
    labelCount,
  };
}
