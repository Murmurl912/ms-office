/**
 * PowerPoint Web 形状与连接线几何求值器（纯 TypeScript 实现）。
 *
 * 完整复现：
 * - `core3.js [88392]` 22 种向导公式字节码虚拟机（opcodes 0..21）与内置坐标系常量（`[59044]`/`[20254]`）
 * - `core3.js [92183]`/`[12185]`/`[35602]` 椭圆弧 `arcTo` 参数角换算与三次贝塞尔拆分
 * - `core3.js [4855]` 翻转/缩放后的内切文本框矩形 (`textRect`) 求值
 * - `core3.js [56825]`/`[21362]` 多子路径 `fillMode 0..5` 明暗着色、奇偶填充、虚线样式与箭头缩放裁切
 */

import {
  compileCustomGeometry,
  getPresetGeometry,
  PRESET_NAME_TO_ID,
  type FormulaArg,
  type GeometryDefinition,
} from './preset-geometries.ts';
import type {
  ArrowEndModel,
  FillModel,
  ResolvedPathModel,
  ShadowModel,
  ShapeGeometryModel,
  ShapeStyleModel,
  StrokeModel,
  Transform2DModel,
} from './model-schema.ts';

export const EMU_PER_PT = 12700;
export const EMU_PER_PX = 9525; // 914400 / 96
export const PX_PER_PT = 96 / 72;
const ANG60K_TO_RAD = Math.PI / 10800000;
const RAD_TO_ANG60K = 10800000 / Math.PI;

export interface Pt2D {
  x: number;
  y: number;
}

export interface EvaluatedSubPath {
  svgD: string;
  fillMode: 0 | 1 | 2 | 3 | 4 | 5;
  stroke: boolean;
  fillRule: 'evenodd' | 'nonzero';
  pointsSample: Pt2D[];
  startPoint?: Pt2D;
  startSecantPoint?: Pt2D;
  endPoint?: Pt2D;
  endSecantPoint?: Pt2D;
}

export interface EvaluatedShapeGeometry {
  subPaths: EvaluatedSubPath[];
  textRectPx: { left: number; top: number; right: number; bottom: number };
  headArrow?: EvaluatedArrowhead;
  tailArrow?: EvaluatedArrowhead;
}

export interface EvaluatedArrowhead {
  kind: string;
  svgD: string;
  filled: boolean;
  strokeOnly: boolean;
}

interface GuideBox {
  w: number;
  h: number;
}

function getBuiltinVar(name: string, b: GuideBox): number | undefined {
  const { w, h } = b;
  const ss = Math.min(w, h);
  const ls = Math.max(w, h);
  switch (name) {
    case 'l':
    case 't':
      return 0;
    case 'r':
    case 'w':
      return w;
    case 'b':
    case 'h':
      return h;
    case 'hc':
    case 'wd2':
      return w * 0.5;
    case 'vc':
    case 'hd2':
      return h * 0.5;
    case 'wd3':
      return w / 3;
    case 'wd4':
      return w * 0.25;
    case 'wd5':
      return w * 0.2;
    case 'wd6':
      return w / 6;
    case 'wd8':
      return w * 0.125;
    case 'wd10':
      return w * 0.1;
    case 'wd12':
      return w / 12;
    case 'wd32':
      return w / 32;
    case 'hd3':
      return h / 3;
    case 'hd4':
      return h * 0.25;
    case 'hd5':
      return h * 0.2;
    case 'hd6':
      return h / 6;
    case 'hd8':
      return h * 0.125;
    case 'hd10':
      return h * 0.1;
    case 'ss':
      return ss;
    case 'ls':
      return ls;
    case 'ssd2':
      return ss * 0.5;
    case 'ssd4':
      return ss * 0.25;
    case 'ssd6':
      return ss / 6;
    case 'ssd8':
      return ss * 0.125;
    case 'ssd16':
      return ss * 0.0625;
    case 'ssd32':
      return ss / 32;
    case 'cd1':
      return 21600000;
    case 'cd2':
      return 10800000;
    case 'cd4':
      return 5400000;
    case 'cd8':
      return 2700000;
    case '3cd4':
      return 16200000;
    case '3cd8':
      return 8100000;
    case '5cd8':
      return 13500000;
    case '7cd8':
      return 18900000;
    default:
      return undefined;
  }
}

function resolveArg(arg: FormulaArg | undefined, env: Map<string, number>, box: GuideBox): number {
  if (typeof arg === 'number') return arg;
  if (arg === undefined) return 0;
  const fromEnv = env.get(arg);
  if (fromEnv !== undefined) return fromEnv;
  const builtin = getBuiltinVar(arg, box);
  if (builtin !== undefined) return builtin;
  const parsed = Number(arg);
  return Number.isNaN(parsed) ? 0 : parsed;
}

function evaluateGuides(
  def: GeometryDefinition,
  adjustOverrides: Readonly<Record<string, number>> | undefined,
  box: GuideBox,
): Map<string, number> {
  const env = new Map<string, number>();
  for (const [k, v] of def.a ?? []) {
    env.set(k, v);
  }
  if (adjustOverrides) {
    for (const [k, v] of Object.entries(adjustOverrides)) {
      if (Number.isFinite(v)) env.set(k, v);
    }
  }

  for (const g of def.g ?? []) {
    const name = g[0];
    const op = g[1];
    const x = resolveArg(g[2], env, box);
    const y = g.length > 3 ? resolveArg(g[3], env, box) : 0;
    const z = g.length > 4 ? resolveArg(g[4], env, box) : 0;
    let out = 0;
    switch (op) {
      case 0:
        out = Math.abs(x);
        break;
      case 1:
        out = Math.sqrt(Math.abs(x));
        break;
      case 2:
        out = x;
        break;
      case 3:
        out = -x;
        break;
      case 4:
        out = Math.atan2(y, x) * RAD_TO_ANG60K;
        break;
      case 5:
        out = x * Math.cos(y * ANG60K_TO_RAD);
        break;
      case 6:
        out = Math.max(x, y);
        break;
      case 7:
        out = Math.min(x, y);
        break;
      case 8:
        out = x * Math.sin(y * ANG60K_TO_RAD);
        break;
      case 9:
        out = x * Math.tan(y * ANG60K_TO_RAD);
        break;
      case 10:
        out = x + y;
        break;
      case 11:
        out = x - y;
        break;
      case 12:
        out = Math.hypot(x, y, z);
        break;
      case 13:
        out = x * y;
        break;
      case 14:
        out = y === 0 ? x : x / y;
        break;
      case 15:
        out = z === 0 ? x * y : (x * y) / z;
        break;
      case 16:
        out = x + (y - z);
        break;
      case 17:
        out = z === 0 ? x + y : (x + y) / z;
        break;
      case 18:
        out = x > 0 ? y : z;
        break;
      case 19:
        out = x * Math.cos(Math.atan2(z, y));
        break;
      case 20:
        out = Math.min(Math.max(x, y), z);
        break;
      case 21:
        out = x * Math.sin(Math.atan2(z, y));
        break;
      default:
        out = 0;
    }
    env.set(name, Number.isFinite(out) ? out : 0);
  }
  return env;
}

function fmt(v: number): string {
  return Number.isFinite(v) ? v.toFixed(2) : '0';
}

/** 将 OOXML arcTo 转换为 ≤90° 的三次贝塞尔曲线段（严格对齐 `core3.js [12185]` 与 `svgshape.min.js`） */
function emitArcToBeziers(
  px: number,
  py: number,
  wR: number,
  hR: number,
  stAngRad: number,
  swAngRad: number,
  parts: string[],
  samples: Pt2D[],
): { endX: number; endY: number } {
  const EPS = 1e-6;
  const rx = Math.abs(wR);
  const ry = Math.abs(hR);
  if (rx < EPS && ry < EPS) return { endX: px, endY: py };
  if (Math.abs(swAngRad) < EPS) return { endX: px, endY: py };

  const deg = rx < EPS || ry < EPS;
  const tStart = deg ? stAngRad : Math.atan2(rx * Math.sin(stAngRad), ry * Math.cos(stAngRad));
  const dir = swAngRad < 0 ? -1 : 1;
  const absSweep = Math.abs(swAngRad);
  let tSweep: number;
  if (absSweep >= 2 * Math.PI - 1e-5) {
    tSweep = 2 * Math.PI;
  } else {
    const endGeom = stAngRad + absSweep * dir;
    const tEnd = deg ? endGeom : Math.atan2(rx * Math.sin(endGeom), ry * Math.cos(endGeom));
    tSweep = (tEnd - tStart) * dir;
    if (tSweep < 0) tSweep += 2 * Math.PI;
  }

  const cx = px - Math.cos(tStart) * rx;
  const cy = py - Math.sin(tStart) * ry;
  const segCount = Math.max(1, Math.ceil((tSweep - 1e-5) / (Math.PI * 0.5)));
  const stepSigned = (tSweep * dir) / segCount;

  let curX = px;
  let curY = py;
  for (let i = 0; i < segCount; i++) {
    const a0 = tStart + stepSigned * i;
    const a1 = a0 + stepSigned;
    const alpha = (4 / 3) * Math.tan((a1 - a0) / 4);
    const cos0 = Math.cos(a0);
    const sin0 = Math.sin(a0);
    const cos1 = Math.cos(a1);
    const sin1 = Math.sin(a1);

    const x0 = cx + rx * cos0;
    const y0 = cy + ry * sin0;
    const c1x = x0 - alpha * rx * sin0;
    const c1y = y0 + alpha * ry * cos0;
    const x3 = cx + rx * cos1;
    const y3 = cy + ry * sin1;
    const c2x = x3 + alpha * rx * sin1;
    const c2y = y3 - alpha * ry * cos1;

    parts.push(`C${fmt(c1x)} ${fmt(c1y)} ${fmt(c2x)} ${fmt(c2y)} ${fmt(x3)} ${fmt(y3)}`);
    samples.push({ x: (curX + c1x + c2x + x3) * 0.25, y: (curY + c1y + c2y + y3) * 0.25 }, { x: x3, y: y3 });
    curX = x3;
    curY = y3;
  }
  return { endX: curX, endY: curY };
}

function buildResolvedPathsGeometry(
  resolvedPaths: readonly ResolvedPathModel[],
  widthPx: number,
  heightPx: number,
): EvaluatedSubPath[] {
  const out: EvaluatedSubPath[] = [];
  for (const sp of resolvedPaths) {
    const sx = sp.width > 0 ? widthPx / sp.width : PX_PER_PT;
    const sy = sp.height > 0 ? heightPx / sp.height : PX_PER_PT;
    const parts: string[] = [];
    const samples: Pt2D[] = [];
    let penX = 0;
    let penY = 0;

    for (const cmd of sp.commands) {
      switch (cmd.kind) {
        case 'moveTo': {
          penX = (cmd.x ?? 0) * sx;
          penY = (cmd.y ?? 0) * sy;
          parts.push(`M${fmt(penX)} ${fmt(penY)}`);
          samples.push({ x: penX, y: penY });
          break;
        }
        case 'lineTo': {
          penX = (cmd.x ?? 0) * sx;
          penY = (cmd.y ?? 0) * sy;
          parts.push(`L${fmt(penX)} ${fmt(penY)}`);
          samples.push({ x: penX, y: penY });
          break;
        }
        case 'arcTo': {
          const res = emitArcToBeziers(
            penX,
            penY,
            (cmd.wR ?? 0) * sx,
            (cmd.hR ?? 0) * sy,
            ((cmd.stAng ?? 0) * Math.PI) / 180,
            ((cmd.swAng ?? 0) * Math.PI) / 180,
            parts,
            samples,
          );
          penX = res.endX;
          penY = res.endY;
          break;
        }
        case 'quadTo': {
          const cx = (cmd.cx ?? 0) * sx;
          const cy = (cmd.cy ?? 0) * sy;
          const x = (cmd.x ?? 0) * sx;
          const y = (cmd.y ?? 0) * sy;
          parts.push(`Q${fmt(cx)} ${fmt(cy)} ${fmt(x)} ${fmt(y)}`);
          samples.push({ x: cx, y: cy }, { x, y });
          penX = x;
          penY = y;
          break;
        }
        case 'cubicTo': {
          const c1x = (cmd.c1x ?? 0) * sx;
          const c1y = (cmd.c1y ?? 0) * sy;
          const c2x = (cmd.c2x ?? 0) * sx;
          const c2y = (cmd.c2y ?? 0) * sy;
          const x = (cmd.x ?? 0) * sx;
          const y = (cmd.y ?? 0) * sy;
          parts.push(`C${fmt(c1x)} ${fmt(c1y)} ${fmt(c2x)} ${fmt(c2y)} ${fmt(x)} ${fmt(y)}`);
          samples.push({ x: c2x, y: c2y }, { x, y });
          penX = x;
          penY = y;
          break;
        }
        case 'close':
          parts.push('Z');
          break;
      }
    }

    const fMode: 0 | 1 | 2 | 3 | 4 | 5 =
      sp.fillMode === 'none'
        ? 0
        : sp.fillMode === 'lighten'
          ? 2
          : sp.fillMode === 'lightenLess'
            ? 3
            : sp.fillMode === 'darken'
              ? 4
              : sp.fillMode === 'darkenLess'
                ? 5
                : 1;
    out.push({
      svgD: parts.join(' '),
      fillMode: fMode,
      stroke: sp.stroke,
      fillRule: sp.fillRule === 'evenodd' ? 'evenodd' : 'nonzero',
      pointsSample: samples,
      startPoint: samples[0],
      startSecantPoint: samples[1],
      endPoint: samples[samples.length - 1],
      endSecantPoint: samples[samples.length - 2],
    });
  }
  return out;
}

const ARROW_W_MUL: Readonly<Record<string, Record<string, number>>> = {
  small: { arrow: 2.5, open: 2.5, default: 2 },
  medium: { arrow: 3.5, open: 3.5, default: 3 },
  large: { arrow: 5, open: 5, default: 5 },
};

const ARROW_L_MUL: Readonly<Record<string, Record<string, number>>> = {
  small: { arrow: 2, open: 2, default: 2 },
  medium: { arrow: 3, open: 3, default: 3 },
  large: { arrow: 4.5, open: 4.5, default: 5 },
};

function buildArrowhead(
  tip: Pt2D,
  towardsBase: Pt2D,
  arrow: ArrowEndModel,
  strokeWidthPx: number,
): EvaluatedArrowhead | undefined {
  const dx = tip.x - towardsBase.x;
  const dy = tip.y - towardsBase.y;
  const len = Math.hypot(dx, dy);
  if (len < 1e-5) return undefined;
  const dirX = dx / len;
  const dirY = dy / len;
  const perpX = -dirY;
  const perpY = dirX;

  const wMap = ARROW_W_MUL[arrow.width] ?? ARROW_W_MUL.medium;
  const lMap = ARROW_L_MUL[arrow.length] ?? ARROW_L_MUL.medium;
  const wMul = wMap[arrow.kind] ?? wMap.default;
  const lMul = lMap[arrow.kind] ?? lMap.default;
  const w = Math.max(1.5, strokeWidthPx) * wMul;
  const l = Math.max(1.5, strokeWidthPx) * lMul;

  const mapPt = (lx: number, ly: number): Pt2D => ({
    x: perpX * lx + dirX * ly + tip.x,
    y: perpY * lx + dirY * ly + tip.y,
  });

  switch (arrow.kind) {
    case 'triangle': {
      const p0 = mapPt(-0.5 * w, -l);
      const p1 = mapPt(0, 0);
      const p2 = mapPt(0.5 * w, -l);
      return {
        kind: arrow.kind,
        svgD: `M${fmt(p0.x)} ${fmt(p0.y)} L${fmt(p1.x)} ${fmt(p1.y)} L${fmt(p2.x)} ${fmt(p2.y)} Z`,
        filled: true,
        strokeOnly: false,
      };
    }
    case 'open':
    case 'arrow': {
      const p0 = mapPt(-0.5 * w, -l);
      const p1 = mapPt(0, 0);
      const p2 = mapPt(0.5 * w, -l);
      return {
        kind: 'open',
        svgD: `M${fmt(p0.x)} ${fmt(p0.y)} L${fmt(p1.x)} ${fmt(p1.y)} L${fmt(p2.x)} ${fmt(p2.y)}`,
        filled: false,
        strokeOnly: true,
      };
    }
    case 'stealth': {
      const p0 = mapPt(-0.5 * w, -l);
      const p1 = mapPt(0, 0);
      const p2 = mapPt(0.5 * w, -l);
      const p3 = mapPt(0, -0.5 * l);
      return {
        kind: arrow.kind,
        svgD: `M${fmt(p0.x)} ${fmt(p0.y)} L${fmt(p1.x)} ${fmt(p1.y)} L${fmt(p2.x)} ${fmt(p2.y)} L${fmt(p3.x)} ${fmt(p3.y)} Z`,
        filled: true,
        strokeOnly: false,
      };
    }
    case 'diamond': {
      const p0 = mapPt(0, 0.5 * l);
      const p1 = mapPt(0.5 * w, 0);
      const p2 = mapPt(0, -0.5 * l);
      const p3 = mapPt(-0.5 * w, 0);
      return {
        kind: arrow.kind,
        svgD: `M${fmt(p0.x)} ${fmt(p0.y)} L${fmt(p1.x)} ${fmt(p1.y)} L${fmt(p2.x)} ${fmt(p2.y)} L${fmt(p3.x)} ${fmt(p3.y)} Z`,
        filled: true,
        strokeOnly: false,
      };
    }
    case 'oval': {
      const rx = 0.5 * w;
      const ry = 0.5 * l;
      const k = 0.5522847498;
      const pts = [
        mapPt(rx, 0),
        mapPt(rx, ry * k),
        mapPt(rx * k, ry),
        mapPt(0, ry),
        mapPt(-rx * k, ry),
        mapPt(-rx, ry * k),
        mapPt(-rx, 0),
        mapPt(-rx, -ry * k),
        mapPt(-rx * k, -ry),
        mapPt(0, -ry),
        mapPt(rx * k, -ry),
        mapPt(rx, -ry * k),
      ];
      return {
        kind: arrow.kind,
        svgD:
          `M${fmt(pts[0].x)} ${fmt(pts[0].y)} ` +
          `C${fmt(pts[1].x)} ${fmt(pts[1].y)} ${fmt(pts[2].x)} ${fmt(pts[2].y)} ${fmt(pts[3].x)} ${fmt(pts[3].y)} ` +
          `C${fmt(pts[4].x)} ${fmt(pts[4].y)} ${fmt(pts[5].x)} ${fmt(pts[5].y)} ${fmt(pts[6].x)} ${fmt(pts[6].y)} ` +
          `C${fmt(pts[7].x)} ${fmt(pts[7].y)} ${fmt(pts[8].x)} ${fmt(pts[8].y)} ${fmt(pts[9].x)} ${fmt(pts[9].y)} ` +
          `C${fmt(pts[10].x)} ${fmt(pts[10].y)} ${fmt(pts[11].x)} ${fmt(pts[11].y)} ${fmt(pts[0].x)} ${fmt(pts[0].y)} Z`,
        filled: true,
        strokeOnly: false,
      };
    }
    default:
      return undefined;
  }
}

export function evaluateShapeGeometry(
  geom: ShapeGeometryModel,
  widthPx: number,
  heightPx: number,
  transform?: Transform2DModel,
  stroke?: StrokeModel | null,
): EvaluatedShapeGeometry {
  const safeW = Math.max(0, widthPx);
  const safeH = Math.max(0, heightPx);

  let def: GeometryDefinition;
  if (geom.isCustom && geom.customGeometry) {
    def = compileCustomGeometry(geom.customGeometry);
  } else {
    const presetKey = geom.preset && PRESET_NAME_TO_ID[geom.preset] !== undefined ? geom.preset : 'rect';
    def = getPresetGeometry(presetKey);
  }

  // 与 `core3.js [92183]` 一致：u=true 使用 1x1 归一化向导盒，否则按宽高比使用 (w/h)*100 x 100 盒
  const box: GuideBox = def.u
    ? { w: 1, h: 1 }
    : safeH <= 1e-6
      ? { w: safeW <= 1e-6 ? 0 : 100, h: 0 }
      : { w: (safeW / safeH) * 100, h: 100 };

  const env = evaluateGuides(def, geom.adjustments, box);
  const outScaleX = box.w > 1e-9 ? safeW / box.w : 1;
  const outScaleY = box.h > 1e-9 ? safeH / box.h : 1;

  // 若导出端已通过 DrawingMlCustomGeometry.resolveAt 计算了自定义路径，直接复用其高精度子路径
  let subPaths: EvaluatedSubPath[];
  if (geom.isCustom && geom.resolvedPaths && geom.resolvedPaths.length > 0) {
    subPaths = buildResolvedPathsGeometry(geom.resolvedPaths, safeW, safeH);
  } else {
    subPaths = def.p.map((sp) => {
      const localScaleX = sp.w !== undefined && sp.w > 0 ? box.w / sp.w : undefined;
      const localScaleY = sp.h !== undefined && sp.h > 0 ? box.h / sp.h : undefined;
      const rx = (arg: FormulaArg): number => {
        const val = resolveArg(arg, env, box);
        const inBox = typeof arg === 'number' && localScaleX !== undefined ? val * localScaleX : val;
        return inBox * outScaleX;
      };
      const ry = (arg: FormulaArg): number => {
        const val = resolveArg(arg, env, box);
        const inBox = typeof arg === 'number' && localScaleY !== undefined ? val * localScaleY : val;
        return inBox * outScaleY;
      };
      const rdx = (arg: FormulaArg): number => {
        const val = resolveArg(arg, env, box);
        const inBox = typeof arg === 'number' && localScaleX !== undefined ? val * localScaleX : val;
        return inBox * outScaleX;
      };
      const rdy = (arg: FormulaArg): number => {
        const val = resolveArg(arg, env, box);
        const inBox = typeof arg === 'number' && localScaleY !== undefined ? val * localScaleY : val;
        return inBox * outScaleY;
      };

      const parts: string[] = [];
      const samples: Pt2D[] = [];
      let penX = 0;
      let penY = 0;
      let isClosed = false;

      for (const seg of sp.s) {
        const op = seg[0];
        if (op === 0) {
          penX = rx(seg[1]);
          penY = ry(seg[2]);
          parts.push(`M${fmt(penX)} ${fmt(penY)}`);
          samples.push({ x: penX, y: penY });
        } else if (op === 1) {
          penX = rx(seg[1]);
          penY = ry(seg[2]);
          parts.push(`L${fmt(penX)} ${fmt(penY)}`);
          samples.push({ x: penX, y: penY });
        } else if (op === 2) {
          const wR = rdx(seg[1]);
          const hR = rdy(seg[2]);
          const stAng = resolveArg(seg[3], env, box) * ANG60K_TO_RAD;
          const swAng = resolveArg(seg[4], env, box) * ANG60K_TO_RAD;
          const res = emitArcToBeziers(penX, penY, wR, hR, stAng, swAng, parts, samples);
          penX = res.endX;
          penY = res.endY;
        } else if (op === 3) {
          const cx = rx(seg[1]);
          const cy = ry(seg[2]);
          const x = rx(seg[3]);
          const y = ry(seg[4]);
          parts.push(`Q${fmt(cx)} ${fmt(cy)} ${fmt(x)} ${fmt(y)}`);
          samples.push({ x: cx, y: cy }, { x, y });
          penX = x;
          penY = y;
        } else if (op === 4) {
          const c1x = rx(seg[1]);
          const c1y = ry(seg[2]);
          const c2x = rx(seg[3]);
          const c2y = ry(seg[4]);
          const x = rx(seg[5]);
          const y = ry(seg[6]);
          parts.push(`C${fmt(c1x)} ${fmt(c1y)} ${fmt(c2x)} ${fmt(c2y)} ${fmt(x)} ${fmt(y)}`);
          samples.push({ x: c1x, y: c1y }, { x: c2x, y: c2y }, { x, y });
          penX = x;
          penY = y;
        } else if (op === 5) {
          parts.push('Z');
          isClosed = true;
        }
      }

      const defaultNoFill = !isClosed && (geom.preset === 'line' || geom.preset === 'lineInv' || geom.preset === 'arc' || (geom.preset?.includes('Connector') ?? false));
      const fillMode = sp.f !== undefined ? sp.f : (defaultNoFill ? 0 : 1);
      return {
        svgD: parts.join(' '),
        fillMode,
        stroke: sp.l !== false,
        fillRule: 'evenodd' as const,
        pointsSample: samples,
        startPoint: samples[0],
        startSecantPoint: samples[1],
        endPoint: samples[samples.length - 1],
        endSecantPoint: samples[samples.length - 2],
      };
    });
  }

  // 内切文本框 textRect（配合 M_text：当 det<0 使用局部水平反镜像抵消反射，保留 Y 轴与 M_outer 一致）
  let left = 0;
  let top = 0;
  let right = safeW;
  let bottom = safeH;
  if (def.i) {
    const rawL = resolveArg(def.i[0], env, box) * outScaleX;
    const rawT = resolveArg(def.i[1], env, box) * outScaleY;
    const rawR = resolveArg(def.i[2], env, box) * outScaleX;
    const rawB = resolveArg(def.i[3], env, box) * outScaleY;
    const mat = transform?.matrixPt;
    const reflectX = mat ? mat[0] * mat[3] - mat[1] * mat[2] < 0 : (transform?.flipX ?? false);
    const fx0 = reflectX ? safeW - rawL : rawL;
    const fx1 = reflectX ? safeW - rawR : rawR;
    left = Math.min(fx0, fx1);
    right = Math.max(fx0, fx1);
    top = Math.min(rawT, rawB);
    bottom = Math.max(rawT, rawB);
  }

  // 连接线 / 线条起止箭头
  let headArrow: EvaluatedArrowhead | undefined;
  let tailArrow: EvaluatedArrowhead | undefined;
  if (stroke && subPaths.length > 0) {
    const sp = subPaths[subPaths.length - 1];
    const lwPx = Math.max(0.75, stroke.widthPt * PX_PER_PT);
    if (stroke.startArrow && stroke.startArrow.kind !== 'none' && sp.startPoint && sp.startSecantPoint) {
      headArrow = buildArrowhead(sp.startPoint, sp.startSecantPoint, stroke.startArrow, lwPx);
    }
    if (stroke.endArrow && stroke.endArrow.kind !== 'none' && sp.endPoint && sp.endSecantPoint) {
      tailArrow = buildArrowhead(sp.endPoint, sp.endSecantPoint, stroke.endArrow, lwPx);
    }
  }

  return {
    subPaths,
    textRectPx: { left, top, right, bottom },
    headArrow,
    tailArrow,
  };
}

export function argbToCssColor(argb: number): string {
  const a = ((argb >>> 24) & 0xff) / 255;
  const r = (argb >>> 16) & 0xff;
  const g = (argb >>> 8) & 0xff;
  const b = argb & 0xff;
  if (a >= 0.998) {
    return `#${((r << 16) | (g << 8) | b).toString(16).padStart(6, '0')}`;
  }
  return `rgba(${r},${g},${b},${a.toFixed(3)})`;
}

export function applyFillModeToArgb(argb: number, fillMode: 0 | 1 | 2 | 3 | 4 | 5): number {
  if (fillMode === 1 || fillMode === 0) return argb >>> 0;
  const a = (argb >>> 24) & 0xff;
  let r = (argb >>> 16) & 0xff;
  let g = (argb >>> 8) & 0xff;
  let b = argb & 0xff;
  const mixWhite = (c: number, keep: number) => Math.max(0, Math.min(255, Math.round(c * keep + 255 * (1 - keep))));
  const mixBlack = (c: number, keep: number) => Math.max(0, Math.min(255, Math.round(c * keep)));

  if (fillMode === 2) {
    r = mixWhite(r, 0.6);
    g = mixWhite(g, 0.6);
    b = mixWhite(b, 0.6);
  } else if (fillMode === 3) {
    r = mixWhite(r, 0.8);
    g = mixWhite(g, 0.8);
    b = mixWhite(b, 0.8);
  } else if (fillMode === 4) {
    r = mixBlack(r, 0.6);
    g = mixBlack(g, 0.6);
    b = mixBlack(b, 0.6);
  } else if (fillMode === 5) {
    r = mixBlack(r, 0.8);
    g = mixBlack(g, 0.8);
    b = mixBlack(b, 0.8);
  }
  return ((a << 24) | (r << 16) | (g << 8) | b) >>> 0;
}

export function computeStrokeDashArrayPx(stroke: StrokeModel): number[] | undefined {
  const dash = stroke.dash;
  if (!dash || dash === 'solid') return undefined;
  const lw = Math.max(0.75, stroke.widthPt * PX_PER_PT);
  const base: readonly number[] | undefined =
    dash === 'dot'
      ? [1, 3]
      : dash === 'dash'
        ? [4, 3]
        : dash === 'dashDot'
          ? [4, 3, 1, 3]
          : dash === 'lgDash' || dash === 'longDash'
            ? [8, 3]
            : dash === 'lgDashDot' || dash === 'longDashDot'
              ? [8, 3, 1, 3]
              : dash === 'lgDashDotDot' || dash === 'longDashDotDot'
                ? [8, 3, 1, 3, 1, 3]
                : dash === 'sysDash'
                  ? [3, 1]
                  : dash === 'sysDot'
                    ? [1, 1]
                    : dash === 'sysDashDot'
                      ? [3, 1, 1, 1]
                      : dash === 'sysDashDotDot'
                        ? [3, 1, 1, 1, 1, 1]
                        : undefined;
  if (!base) return undefined;
  return base.map((v, i) => {
    const raw = v * lw;
    if (stroke.cap === 'round' || stroke.cap === 'square') {
      return Math.max(0.5, i % 2 === 0 ? raw - lw : raw + lw);
    }
    return raw;
  });
}

export function describeShadowSvgFilter(id: string, s: ShadowModel): string {
  const blurPx = Math.max(0, s.blurRadiusPt * PX_PER_PT * 0.5);
  const distPx = s.distancePt * PX_PER_PT;
  const rad = (s.angleDeg * Math.PI) / 180;
  const dx = Math.cos(rad) * distPx;
  const dy = Math.sin(rad) * distPx;
  const a = ((s.colorArgb >>> 24) & 0xff) / 255;
  const rgb = argbToCssColor((s.colorArgb & 0xffffff) | 0xff000000);
  return `<filter id="${id}" x="-30%" y="-30%" width="160%" height="160%"><feDropShadow dx="${fmt(dx)}" dy="${fmt(dy)}" stdDeviation="${fmt(blurPx)}" flood-color="${rgb}" flood-opacity="${a.toFixed(3)}"/></filter>`;
}

export type { FillModel, ShapeStyleModel };
