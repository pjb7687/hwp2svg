/**
 * HWP gradation (그러데이션) geometry shared by the SVG and HTML renderers.
 *
 * Fields (HWP 5.0 표 28/30, OWPML <hc:gradation>):
 *   type        LINEAR (줄무늬) | RADIAL (원형) | CONICAL (원뿔) | SQUARE (사각)
 *   angle       기울임, degrees
 *   centerX/Y   가로/세로 중심, 0..100 = percent of the filled box
 *   step        번짐 정도: number of colour bands (0/1 = smooth)
 *   stepCenter  번짐 중심, 0..100: where the middle of the colour ramp falls
 *
 * Linear gradients, as Hancom draws them:
 *   - the axis points along (sin a, -cos a) in y-down page space: angle 0 runs
 *     bottom → top, 90 left → right, 180 top → bottom;
 *   - the axis spans the whole box, so every angle covers it edge to edge;
 *   - the first colour sits where the 중심 point projects onto the axis and the
 *     ramp runs from there to both ends. A centre at an end of the axis gives
 *     a one-way ramp; centre 50 gives a mirrored (axial) ramp.
 * Earlier versions ignored the centre and step and ran angle 0 top → bottom,
 * so a one-way bar could come out reversed or restart half-way.
 */

import type { BorderFillInfo } from './svg-types.js';

export interface GradationSpec {
  type?: string;
  angle?: number;
  centerX?: number;
  centerY?: number;
  step?: number;
  stepCenter?: number;
  colors: string[];
}

export interface GradientStop { offset: number; color: string }

export interface LinearAxis { x1: number; y1: number; x2: number; y2: number }

const clamp01 = (v: number) => Math.min(1, Math.max(0, v));
const pct = (v: number | undefined, def: number) =>
  (typeof v === 'number' && Number.isFinite(v) ? Math.min(100, Math.max(0, v)) : def) / 100;

/** Axis of a linear gradation over the box (x, y, w, h): from the start point to the end point. */
export function linearAxis(angle: number, x: number, y: number, w: number, h: number): LinearAxis {
  const a = (((angle % 360) + 360) % 360) * Math.PI / 180;
  let dx = Math.sin(a), dy = -Math.cos(a);
  if (Math.abs(dx) < 1e-9) dx = 0;
  if (Math.abs(dy) < 1e-9) dy = 0;
  const half = (Math.abs(dx) * w + Math.abs(dy) * h) / 2;
  const cx = x + w / 2, cy = y + h / 2;
  return { x1: cx - dx * half, y1: cy - dy * half, x2: cx + dx * half, y2: cy + dy * half };
}

function hexToRgb(c: string): [number, number, number] | null {
  const m = /^#([0-9a-f]{6})$/i.exec(c.trim());
  if (!m) return null;
  const n = parseInt(m[1], 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

function mix(a: string, b: string, t: number): string {
  const ra = hexToRgb(a), rb = hexToRgb(b);
  if (!ra || !rb) return t < 0.5 ? a : b;
  const ch = (i: number) => Math.round(ra[i] + (rb[i] - ra[i]) * t).toString(16).padStart(2, '0');
  return `#${ch(0)}${ch(1)}${ch(2)}`.toUpperCase();
}

/** Colour of the ramp at t ∈ [0,1], colours evenly spaced. */
function sample(colors: string[], t: number): string {
  if (colors.length === 1) return colors[0];
  const c = clamp01(t) * (colors.length - 1);
  const i = Math.min(Math.floor(c), colors.length - 2);
  return mix(colors[i], colors[i + 1], c - i);
}

/** Ramp from the first to the last colour along [0,1], before the centre is applied:
 *  번짐 정도 splits it into `step` flat bands, and 번짐 중심 moves the middle of the
 *  ramp to `stepCenter` (50 = even). */
export function rampStops(spec: GradationSpec): GradientStop[] {
  const colors = spec.colors;
  if (colors.length === 0) return [];
  if (colors.length === 1) return [{ offset: 0, color: colors[0] }, { offset: 1, color: colors[0] }];
  const c = pct(spec.stepCenter, 50);
  const warp = (m: number) => (m <= 0.5 ? 2 * m * c : c + (m - 0.5) * 2 * (1 - c));
  const bands = Math.floor(spec.step ?? 0);
  if (bands <= 1 || bands > 255) {
    // Smooth: place each colour at its warped position.
    return colors.map((color, i) => ({ offset: warp(i / (colors.length - 1)), color }));
  }
  const stops: GradientStop[] = [];
  for (let i = 0; i < bands; i++) {
    const color = sample(colors, i / (bands - 1));
    stops.push({ offset: warp(i / bands), color }, { offset: warp((i + 1) / bands), color });
  }
  return stops;
}

/** Stops along the linear axis of the box, with the first colour at the projected centre. */
export function linearStops(spec: GradationSpec, x: number, y: number, w: number, h: number): GradientStop[] {
  const ramp = rampStops(spec);
  if (ramp.length === 0) return ramp;
  const axis = linearAxis(spec.angle ?? 0, x, y, w, h);
  const ax = axis.x2 - axis.x1, ay = axis.y2 - axis.y1;
  const len2 = ax * ax + ay * ay;
  if (len2 <= 0) return ramp;
  const px = x + w * pct(spec.centerX, 0), py = y + h * pct(spec.centerY, 0);
  const center = clamp01(((px - axis.x1) * ax + (py - axis.y1) * ay) / len2);
  const out: GradientStop[] = [];
  if (center > 0) {
    for (let i = ramp.length - 1; i >= 0; i--) out.push({ offset: center * (1 - ramp[i].offset), color: ramp[i].color });
  }
  if (center < 1) {
    for (const s of ramp) out.push({ offset: center + (1 - center) * s.offset, color: s.color });
  }
  return out;
}

function isLinear(spec: GradationSpec): boolean {
  const t = (spec.type ?? 'LINEAR').toUpperCase();
  return t === 'LINEAR' || t === '1';
}

function stopsSvg(stops: GradientStop[]): string {
  return stops.map((s) => `<stop offset="${(clamp01(s.offset) * 100).toFixed(2)}%" stop-color="${s.color}"/>`).join('');
}

/** SVG gradient definition for a box: returns the <defs> markup and the fill reference.
 *  RADIAL/CONICAL/SQUARE are drawn as a radial ramp from the centre to the farthest corner
 *  (SVG has no conical or square gradient). */
export function svgGradation(spec: GradationSpec, id: string, x: number, y: number, w: number, h: number): { defs: string; fill: string } {
  const f = (n: number) => n.toFixed(2);
  if (spec.colors.length === 1) return { defs: '', fill: spec.colors[0] };
  if (isLinear(spec)) {
    const a = linearAxis(spec.angle ?? 0, x, y, w, h);
    const stops = stopsSvg(linearStops(spec, x, y, w, h));
    return {
      defs: `<defs><linearGradient id="${id}" gradientUnits="userSpaceOnUse" x1="${f(a.x1)}" y1="${f(a.y1)}" x2="${f(a.x2)}" y2="${f(a.y2)}">${stops}</linearGradient></defs>`,
      fill: `url(#${id})`,
    };
  }
  const cx = x + w * pct(spec.centerX, 50), cy = y + h * pct(spec.centerY, 50);
  const r = Math.hypot(Math.max(cx - x, x + w - cx), Math.max(cy - y, y + h - cy));
  return {
    defs: `<defs><radialGradient id="${id}" gradientUnits="userSpaceOnUse" cx="${f(cx)}" cy="${f(cy)}" r="${f(r)}">${stopsSvg(rampStops(spec))}</radialGradient></defs>`,
    fill: `url(#${id})`,
  };
}

/** CSS background for the same gradation. CSS linear-gradient angles use the same
 *  convention as HWP (0deg points up, 90deg right) and the same box-spanning line.
 *  `w`/`h` (any unit) only matter for the centre of a slanted gradient. */
export function cssGradation(spec: GradationSpec, w = 1, h = 1): string {
  if (spec.colors.length === 1) return `background-color:${spec.colors[0]}`;
  const list = (stops: GradientStop[]) =>
    stops.map((s) => `${s.color} ${(clamp01(s.offset) * 100).toFixed(2)}%`).join(', ');
  if (isLinear(spec)) {
    const angle = (((spec.angle ?? 0) % 360) + 360) % 360;
    return `background:linear-gradient(${angle}deg, ${list(linearStops(spec, 0, 0, w > 0 ? w : 1, h > 0 ? h : 1))})`;
  }
  const at = `${(pct(spec.centerX, 50) * 100).toFixed(0)}% ${(pct(spec.centerY, 50) * 100).toFixed(0)}%`;
  return `background:radial-gradient(farthest-corner at ${at}, ${list(rampStops(spec))})`;
}

/** The gradation fields of a borderFill. */
export function gradationOf(bf: BorderFillInfo): GradationSpec {
  return {
    type: bf.gradientType, angle: bf.gradientAngle,
    centerX: bf.gradientCenterX, centerY: bf.gradientCenterY,
    step: bf.gradientStep, stepCenter: bf.gradientStepCenter,
    colors: bf.gradientColors ?? [],
  };
}
