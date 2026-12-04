import type { PointMap } from "./breaks.ts";
import type { Slide } from "./native-chart.ts";
import {
  type Pt,
  type Rect,
  addLabel,
  addSegment,
  boxesMeet,
  isDark,
  parseShown,
  textWidth,
} from "./shared.ts";

export type MarkerShape = "none" | "circle" | "square" | "diamond" | "triangle";
export type LineStyle = "solid" | "dash" | "none";
export type PointLabels = "none" | "all" | "last";

/** A datasheet series; think-cell draws each one as columns or as a line. */
export type SeriesSpec = {
  name: string;
  color: string;
  /** A net line draws a level across each column, as think-cell's Net Line; it does not stack. */
  /** A table series leaves the chart for a row of the data table under the category axis. */
  type?: "column" | "line" | "net" | "table";
  /** How a net line's levels join: not at all, by diagonal connectors, or as a step line. */
  netJoin?: "none" | "connectors" | "step";
  /** A line on the secondary axis gets its own scale, shown on the right. */
  axis?: "primary" | "secondary";
  marker?: MarkerShape;
  smooth?: boolean;
  lineStyle?: LineStyle;
  labels?: PointLabels;
  /** A data table row's own number format; the chart's by default. */
  unit?: UnitFormat;
};

/** think-cell error bars: at each category, a bar that spans two series' points (football field charts). */
export type ErrorBarSpec = { from: string; to: string; color?: string; weight?: number };

export type UnitFormat = { prefix?: string; suffix?: string; decimals?: number };

/** What the line drawings need from the column chart's layout. */
export type LineFrame = {
  bar: boolean;
  series: SeriesSpec[];
  lines: number[];
  columns: { label: string; values: (number | null)[] }[];
  slotW: number;
  /** Column-space x of a category's point. */
  xAt: (ci: number) => number;
  catLen: number;
  valLen: number;
  map: PointMap;
  /** Column-space y of a series' value, on that series' axis. */
  yOfSeries: (si: number, v: number) => number;
  fmtSeries: (si: number, v: number) => string;
  /** Label font size. */
  fs: number;
  /** Labels already placed, which a point label steps around. */
  avoid?: Rect[];
  /** Rules drawn under the labels (a value line); a label they cross knocks them out. */
  rules?: [Pt, Pt][];
  /** Column segments under the labels; a label on a dark one turns white. */
  fills?: { rect: Rect; color: string }[];
  /** Lines bridge blank cells (think-cell's Interpolate). */
  interpolate?: boolean;
};

const AXIS_INK = "#000000";

export const isLine = (s: SeriesSpec | undefined) => s?.type === "line";
export const isNet = (s: SeriesSpec | undefined) => s?.type === "net";
export const isTable = (s: SeriesSpec | undefined) => s?.type === "table";

const DASH = { solid: "Continuous", dash: "Dash", none: "None" } as const;
export const nativeLineStyle = (s: SeriesSpec) => DASH[s.lineStyle ?? "solid"];

const NATIVE_MARKER = {
  none: "None",
  circle: "Circle",
  square: "Square",
  diamond: "Diamond",
  triangle: "Triangle",
} as const;
export const nativeMarker = (s: SeriesSpec) => NATIVE_MARKER[s.marker ?? "none"];

const SHAPE = {
  circle: "Ellipse",
  square: "Rectangle",
  diamond: "Diamond",
  triangle: "Triangle",
} as const;

/** A line's points in column space, one per category at its centre; a blank cell is null, a gap. */
export function linePoints(f: LineFrame, si: number): (Pt | null)[] {
  return f.columns.map((col, ci) => {
    const v = col.values[si];
    return v == null ? null : { x: f.xAt(ci), y: f.yOfSeries(si, v) };
  });
}

/** The path a line draws: with Interpolate on, a gap between two points is bridged straight. */
export function linePath(f: LineFrame, si: number): (Pt | null)[] {
  return f.interpolate ? bridgeGaps(linePoints(f, si)) : linePoints(f, si);
}

/** Fills each interior null with the point on the straight line between its known neighbours. */
export function bridgeGaps(pts: (Pt | null)[]): (Pt | null)[] {
  return pts.map((p, i) => {
    if (p) return p;
    const a = pts.slice(0, i).findLastIndex((q) => q !== null);
    const b = pts.findIndex((q, j) => j > i && q !== null);
    if (a < 0 || b < 0) return null;
    const [pa, pb] = [pts[a]!, pts[b]!];
    const t = (i - a) / (b - a);
    return { x: pa.x + (pb.x - pa.x) * t, y: pa.y + (pb.y - pa.y) * t };
  });
}

export function addMarker(
  slide: Slide,
  at: Pt,
  shape: Exclude<MarkerShape, "none">,
  color: string,
  size = shape === "circle" ? 5.5 : 6,
) {
  const m = slide.shapes.addGeometricShape(SHAPE[shape], {
    left: at.x - size / 2,
    top: at.y - size / 2,
    width: size,
    height: size,
  });
  m.fill.setSolidColor(color);
  m.lineFormat.color = "#FFFFFF";
  m.lineFormat.weight = 0.5;
}

/** Profile lines: a bar chart's lines run down the categories, so they are drawn as shapes, not a native chart. */
export function drawProfileLines(slide: Slide, f: LineFrame): void {
  for (const si of f.lines) {
    const s = f.series[si]!;
    const pts = linePoints(f, si).map((p) => p && f.map(p));
    const path = linePath(f, si).map((p) => p && f.map(p));
    if ((s.lineStyle ?? "solid") !== "none") {
      for (let i = 0; i < pts.length - 1; i++) {
        const [a, b] = [path[i], path[i + 1]];
        if (!a || !b) continue;
        const seg = addSegment(slide, a, b);
        seg.lineFormat.color = s.color;
        seg.lineFormat.weight = 1.75;
        if (s.lineStyle === "dash") seg.lineFormat.presetDash = "dash";
      }
    }
    const marker = s.marker ?? "none";
    if (marker !== "none") for (const p of pts) if (p) addMarker(slide, p, marker, s.color);
  }
}

/** Series that share an error bar with a larger value at a category: their label goes on the low side. */
function lowSide(f: LineFrame, bars: ErrorBarSpec[]): (si: number, ci: number) => boolean {
  const index = (name: string) => f.series.findIndex((s) => s.name === name);
  const pairs = bars
    .map((b) => [index(b.from), index(b.to)] as const)
    .filter(([a, b]) => a >= 0 && b >= 0);
  return (si, ci) => {
    const v = f.columns[ci]!.values;
    return pairs.some(
      ([a, b]) =>
        (a === si && (v[b] ?? 0) > (v[a] ?? 0)) || (b === si && (v[a] ?? 0) > (v[b] ?? 0)),
    );
  };
}

/** Point labels: above a column chart's point (below on an error bar's low end), right of a profile's point. */
export function drawPointLabels(slide: Slide, f: LineFrame, bars: ErrorBarSpec[]): void {
  const env = labelEnv(f, bars);
  const byCat = new Map<number, PointLabel[]>();
  for (const si of f.lines) {
    const mode = f.series[si]!.labels ?? "none";
    if (mode === "none") continue;
    const pts = linePoints(f, si);
    const last = pts.findLastIndex((p) => p !== null);
    pts.forEach((pt, ci) => {
      if (!pt || (mode === "last" && ci !== last)) return;
      const list = byCat.get(ci) ?? [];
      list.push(placePointLabel(f, env, si, ci, f.map(pt)));
      byCat.set(ci, list);
    });
  }
  for (const [ci, list] of byCat) {
    if (!f.bar && besideColumn(slide, f, env, ci, list)) continue;
    if (f.bar) spread(list, 0);
    else spread(list, 0, f.map({ x: 0, y: 0 }).y - env.h * 2, env.base.y);
    for (const item of list) drawPointLabel(slide, f, env, item);
  }
}

/** Crowded labels at the last point stack in point order right of the points, where room allows. */
function besideColumn(
  slide: Slide,
  f: LineFrame,
  env: LabelEnv,
  ci: number,
  list: PointLabel[],
): boolean {
  const ys = list.map((l) => l.p.y).sort((a, b) => a - b);
  const crowded = list.length >= 3 && ys.some((y, i) => i && y - ys[i - 1]! < env.h);
  const room = f.map({ x: f.catLen, y: 0 }).x - Math.max(...list.map((l) => l.p.x)) - 4;
  if (!crowded || ci !== f.columns.length - 1 || room < Math.max(...list.map((l) => l.w)) - 6)
    return false;
  // Rows match the series names' spread, so each value sits level with its name.
  const items = list.map((l) => ({ l, y: l.p.y, h: env.h }));
  spread(items, 0, f.map({ x: 0, y: -f.fs }).y, f.map({ x: 0, y: f.valLen + f.fs }).y);
  for (const { l, y } of items) {
    const box = { left: l.p.x + 3, top: y - env.h / 2, width: l.w, height: env.h };
    f.avoid?.push({ left: box.left + 4, top: box.top + 2, width: l.w - 8, height: env.h - 4 });
    addLabel(slide, l.text, box, {
      size: f.fs,
      color: inkOver(f, box),
      align: "Left",
      valign: "Middle",
    });
  }
  return true;
}

type LabelEnv = {
  h: number;
  base: Pt;
  low: (si: number, ci: number) => boolean;
  lines: (Pt | null)[][];
  thickBar: (si: number, ci: number, w: number) => ErrorBarSpec | undefined;
  barWeight: (si: number) => number;
};

function labelEnv(f: LineFrame, bars: ErrorBarSpec[]): LabelEnv {
  const index = (name: string) => f.series.findIndex((x) => x.name === name);
  const ends = (b: ErrorBarSpec) => [index(b.from), index(b.to)] as const;
  return {
    h: f.fs * 1.5,
    base: f.map({ x: 0, y: f.valLen }),
    low: lowSide(f, bars),
    lines: f.lines
      .filter((si) => f.series[si]!.lineStyle !== "none")
      .map((si) => linePath(f, si).map((pt) => (pt ? f.map(pt) : null))),
    // A football bar long and thick enough to hold a label, by either end's series.
    thickBar: (si, ci, w) =>
      bars.find((b) => {
        const [a, z] = ends(b);
        if ((b.weight ?? 0) < f.fs * 0.9 || (a !== si && z !== si)) return false;
        const v = f.columns[ci]!.values;
        return Math.abs(f.yOfSeries(a, v[a] ?? 0) - f.yOfSeries(z, v[z] ?? 0)) >= w + 4;
      }),
    barWeight: (si) =>
      Math.max(0, ...bars.filter((b) => ends(b).includes(si)).map((b) => b.weight ?? 1)),
  };
}

/** Where one point's label goes, before labels at the same category spread apart. */
function placePointLabel(f: LineFrame, env: LabelEnv, si: number, ci: number, p: Pt): PointLabel {
  const { h, base } = env;
  const text = f.fmtSeries(si, f.columns[ci]!.values[si] ?? 0);
  const w = textWidth(text, f.fs) + 8;
  const size = f.bar ? w : h;
  // A label under a point on the baseline would sit on the category names, so it goes above.
  const fitsUnder = f.bar ? p.x - 8 - w >= base.x : p.y + 4 + h <= base.y;
  const at = (u: boolean) =>
    f.bar ? (u ? p.x - 4 - w / 2 : p.x + 4 + w / 2) : u ? p.y + 4 + h / 2 : p.y - 4 - h / 2;
  const hit = (u: boolean, y = at(u)) => {
    const box = f.bar
      ? { left: y - w / 2, top: p.y - h / 2, width: w, height: h }
      : { left: p.x - w / 2, top: y - h / 2, width: w, height: h };
    return (f.avoid ?? []).find((b) => boxesMeet(b, box));
  };
  const one = { text, p, w, h: size, hit };
  const low = env.low(si, ci);
  const squeezed = low && !fitsUnder ? lowEndLabel(f, env, si, ci, p) : null;
  if (squeezed) return { ...one, ...squeezed };
  // A label that would cover a segment label takes the point's other side, or steps past it.
  const pref = low && fitsUnder;
  const under = hit(pref) && (fitsUnder || pref) && !hit(!pref) ? !pref : pref;
  let y = at(under);
  for (let b = hit(under, y), n = 0; b && n < 8; b = hit(under, y), n++) {
    const [lo, len] = f.bar ? [b.left, b.width] : [b.top, b.height];
    y = under !== f.bar ? lo + len + size / 2 + 1 : lo - size / 2 - 1;
  }
  return { ...one, under, y };
}

/** A low end with no room outside: inside a thick bar from that end, else just above the bar. */
function lowEndLabel(f: LineFrame, env: LabelEnv, si: number, ci: number, p: Pt) {
  const { h } = env;
  const w = textWidth(f.fmtSeries(si, f.columns[ci]!.values[si] ?? 0), f.fs) + 8;
  const bar = env.thickBar(si, ci, f.bar ? w : h);
  if (bar) {
    const color = isDark(bar.color ?? "#000000") ? "#FFFFFF" : "#000000";
    return { under: false, y: f.bar ? p.x + 4 + w / 2 : p.y - 4 - h / 2, color };
  }
  const thick = f.bar ? env.barWeight(si) : 0;
  if (thick && f.slotW / 2 >= thick / 2 + h)
    return { under: false, y: p.x - 4 + w / 2, py: -(thick / 2 + h / 2 - 2) };
  return null;
}

function drawPointLabel(slide: Slide, f: LineFrame, env: LabelEnv, item: PointLabel): void {
  const { h } = env;
  const { text, p, w } = item;
  const { under, y, dx } =
    f.bar || item.color
      ? { ...item, dx: 0 }
      : clearSpot(f, p, w, h, item.under, item.y, env.lines, item.hit);
  const box = f.bar
    ? { left: y - w / 2, top: p.y + (item.py ?? 0) - h / 2, width: w, height: h }
    : // A centred label stays right of the value axis at the plot's left edge.
      {
        left: Math.max(p.x + dx - w / 2, dx ? -Infinity : f.map({ x: 0, y: 0 }).x - 2),
        top: y - h / 2,
        width: w,
        height: h,
      };
  f.avoid?.push({ left: box.left + 4, top: box.top + 2, width: w - 8, height: h - 4 });
  const knock = !item.color && (f.rules ?? []).some(([a, b]) => segmentMeets(a, b, box));
  const tb = addLabel(slide, text, box, {
    size: f.fs,
    color: item.color ?? (knock ? "#000000" : inkOver(f, box)),
    align: f.bar ? (under ? "Right" : "Left") : "Center",
    valign: f.bar || dx ? "Middle" : under ? "Top" : "Bottom",
  });
  if (knock) tb.fill.setSolidColor("#FFFFFF");
}

/** Ink cut by a column segment's edge reads half on the fill and half off it. */
function straddlesFill(f: LineFrame, ink: Rect): boolean {
  return (f.fills ?? []).some(
    ({ rect: b }) =>
      boxesMeet(b, ink) &&
      !(
        ink.left >= b.left &&
        ink.top >= b.top &&
        ink.left + ink.width <= b.left + b.width &&
        ink.top + ink.height <= b.top + b.height
      ),
  );
}

/** Black, or white over the dark column segment that holds the label's ink. */
function inkOver(f: LineFrame, box: Rect): string {
  const ink = {
    left: box.left + 4,
    top: box.top + 2,
    width: box.width - 8,
    height: box.height - 4,
  };
  const r = (f.fills ?? []).find(({ rect: b }) => boxesMeet(b, ink) && !straddlesFill(f, ink));
  return r && isDark(r.color) ? "#FFFFFF" : "#000000";
}

type PointLabel = {
  text: string;
  p: Pt;
  w: number;
  under: boolean;
  y: number;
  h: number;
  hit: (u: boolean, y?: number) => Rect | undefined;
  /** Set when the label sits inside a football bar. */
  color?: string;
  /** A bar label's lift off its row, when it sits above the bar. */
  py?: number;
};

/** Whether segment a-b passes through rect r (Liang-Barsky clip). */
export function segmentMeets(a: Pt, b: Pt, r: Rect): boolean {
  let t0 = 0,
    t1 = 1;
  const dx = b.x - a.x,
    dy = b.y - a.y;
  const edges: [number, number][] = [
    [-dx, a.x - r.left],
    [dx, r.left + r.width - a.x],
    [-dy, a.y - r.top],
    [dy, r.top + r.height - a.y],
  ];
  for (const [p, q] of edges) {
    if (p === 0) {
      if (q < 0) return false;
      continue;
    }
    const t = q / p;
    if (p < 0) t0 = Math.max(t0, t);
    else t1 = Math.min(t1, t);
    if (t0 > t1) return false;
  }
  return true;
}

const crossesLines = (lines: (Pt | null)[][], r: Rect) =>
  lines.some((pts) =>
    pts.some((a, i) => {
      const b = pts[i + 1];
      return a && b ? segmentMeets(a, b, r) : false;
    }),
  );

/** A column chart's point label moves to the point's other side, then beside it, when a series line runs through it. */
function clearSpot(
  f: LineFrame,
  p: Pt,
  w: number,
  h: number,
  under: boolean,
  y: number,
  lines: (Pt | null)[][],
  hit: (u: boolean, y?: number) => Rect | undefined,
): { under: boolean; y: number; dx: number } {
  // The ink is narrower than the box, which pads 4pt each side.
  const ink = (dx: number, cy: number) => ({
    left: p.x + dx - w / 2 + 4,
    top: cy - h / 2 + 2,
    width: w - 8,
    height: h - 4,
  });
  const free = (dx: number, cy: number) =>
    !crossesLines(lines, ink(dx, cy)) &&
    !straddlesFill(f, ink(dx, cy)) &&
    !(f.avoid ?? []).some((b) => boxesMeet(b, ink(dx, cy)));
  if (free(0, y)) return { under, y, dx: 0 };
  const other = under ? p.y - 4 - h / 2 : p.y + 4 + h / 2;
  const base = f.map({ x: 0, y: f.valLen }).y;
  if (!hit(!under) && free(0, other) && other + h / 2 <= base)
    return { under: !under, y: other, dx: 0 };
  const left = f.map({ x: 0, y: 0 }).x;
  const right = f.map({ x: f.catLen, y: 0 }).x;
  const top = f.map({ x: 0, y: 0 }).y - h;
  // Nearest spot first: beside the point, then further above or below it.
  const spots = [w / 2 + 2, -w / 2 - 2, 0]
    .flatMap((dx) => [-0.5, 0.5, 0, -1.5, 1.5, -2.5, 2.5].map((k) => ({ dx, dy: k * h })))
    .filter(({ dx, dy }) => dx !== 0 || Math.abs(dy) > h)
    .sort((p, q) => Math.hypot(p.dx, p.dy) - Math.hypot(q.dx, q.dy));
  // With no free spot, the one fewest lines cross.
  const covers = (f.avoid ?? []).some((b) => boxesMeet(b, ink(0, y)));
  let best = { under, y, dx: 0, n: covers ? Infinity : crossings(lines, ink(0, y)) };
  for (const { dx, dy } of spots) {
    const cy = p.y + dy;
    if (p.x + dx + w / 2 - 4 > right || p.x + dx - w / 2 + 4 < left) continue;
    if (cy + h / 2 > base || cy - h / 2 < top) continue;
    if (free(dx, cy)) return { under: dy > 0, y: cy, dx };
    if ((f.avoid ?? []).some((b) => boxesMeet(b, ink(dx, cy)))) continue;
    const n = crossings(lines, ink(dx, cy));
    if (n < best.n) best = { under: dy > 0, y: cy, dx, n };
  }
  return { under: best.under, y: best.y, dx: best.dx };
}

const crossings = (lines: (Pt | null)[][], r: Rect) =>
  lines.reduce(
    (n, pts) =>
      n +
      pts.filter((a, i) => {
        const b = pts[i + 1];
        return a && b ? segmentMeets(a, b, r) : false;
      }).length,
    0,
  );

/** Pushes labels apart along one axis so none overlap, keeping their order and, room allowing, the range. */
export function spread(
  items: { y: number; h?: number }[],
  gap: number,
  lo = -Infinity,
  hi = Infinity,
): void {
  items.sort((p, q) => p.y - q.y);
  const half = (i: number) => (items[i]!.h ?? gap) / 2;
  const need = items.reduce((s, _x, i) => s + half(i) * 2, 0);
  if (need > hi - lo) [lo, hi] = [(lo + hi - need) / 2, (lo + hi + need) / 2];
  for (let i = 0; i < items.length; i++) {
    const floor = i ? items[i - 1]!.y + half(i - 1) + half(i) : lo + half(i);
    items[i]!.y = Math.max(items[i]!.y, floor);
  }
  for (let i = items.length - 1; i >= 0; i--) {
    const ceil = i < items.length - 1 ? items[i + 1]!.y - half(i + 1) - half(i) : hi - half(i);
    items[i]!.y = Math.max(lo + half(i), Math.min(items[i]!.y, ceil));
  }
}

/** Error bars between two series at every category; a thin bar gets caps, a thick one is a football field bar. */
export function drawErrorBars(slide: Slide, f: LineFrame, bars: ErrorBarSpec[]): void {
  const index = (name: string) => f.series.findIndex((s) => s.name === name);
  for (const spec of bars) {
    const a = index(spec.from);
    const b = index(spec.to);
    if (a < 0 || b < 0 || a === b) continue;
    const weight = spec.weight ?? 1.25;
    const color = spec.color ?? "#334155";
    f.columns.forEach((col, ci) => {
      const x = f.xAt(ci);
      const p = f.map({ x, y: f.yOfSeries(a, col.values[a] ?? 0) });
      const q = f.map({ x, y: f.yOfSeries(a, col.values[b] ?? 0) });
      const bar = addSegment(slide, p, q);
      bar.lineFormat.color = color;
      bar.lineFormat.weight = weight;
      if (weight >= 4) return;
      for (const end of [p, q]) {
        const cap = f.bar
          ? addSegment(slide, { x: end.x, y: end.y - 3 }, { x: end.x, y: end.y + 3 })
          : addSegment(slide, { x: end.x - 3, y: end.y }, { x: end.x + 3, y: end.y });
        cap.lineFormat.color = color;
        cap.lineFormat.weight = weight;
      }
    });
  }
}

/** Round tick steps (1, 2, 2.5 or 5 × 10^n) that give about five ticks. */
export function niceTicks(min: number, max: number, target = 5): number[] {
  const span = max - min;
  if (!(span > 0)) return [min];
  const raw = span / target;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw) ?? raw;
  const ticks: number[] = [];
  for (let v = Math.ceil(min / step - 1e-9) * step; v <= max + step * 1e-6; v += step) {
    ticks.push(Math.round(v / step) * step);
  }
  return ticks;
}

/** The widest tick label a scale prints, for the gutter beside the plot. */
export function tickGutter(
  min: number,
  max: number,
  fmt: (v: number) => string,
  fs: number,
): number {
  return Math.max(...niceTicks(min, max).map((t) => textWidth(fmt(t), fs))) + 8;
}

/**
 * A think-cell value axis: a rule with ticks and labels, left of a column chart's plot or below a bar
 * chart's; `side` "end" is the secondary axis right of a column chart.
 */
export function drawValueAxis(
  slide: Slide,
  f: LineFrame,
  scale: AxisScale,
  side: "start" | "end",
): void {
  const atEnd = side === "end" || f.bar;
  const x = atEnd ? f.catLen : 0;
  const out = atEnd ? 1 : -1;
  const rule = addSegment(slide, f.map({ x, y: 0 }), f.map({ x, y: f.valLen }));
  rule.lineFormat.color = AXIS_INK;
  rule.lineFormat.weight = 0.75;
  for (const t of axisTicks(f, scale)) {
    const y = scale.yOf(t);
    const a = f.map({ x, y });
    const b = f.map({ x: x + out * 3, y });
    const tick = addSegment(slide, a, b);
    tick.lineFormat.color = AXIS_INK;
    tick.lineFormat.weight = 0.75;
    const text = scale.fmt(t);
    const w = textWidth(text, f.fs) + 6;
    const box = f.bar
      ? { left: b.x - w / 2, top: b.y + 1, width: w, height: f.fs * 1.25 }
      : {
          left: out < 0 ? b.x - w - 1 : b.x + 1,
          top: b.y - f.fs * 0.75,
          width: w,
          height: f.fs * 1.5,
        };
    addLabel(slide, text, box, {
      size: f.fs,
      color: AXIS_INK,
      align: f.bar ? "Center" : out < 0 ? "Right" : "Left",
      valign: f.bar ? "Top" : "Middle",
    });
  }
}

/** think-cell's value axis gridlines: a light rule across the plot at every tick but the baseline. */
export function drawGridlines(slide: Slide, f: LineFrame, scale: AxisScale): void {
  for (const t of axisTicks(f, scale)) {
    const y = scale.yOf(t);
    if (y >= f.valLen - 0.5 || y <= 0.5) continue;
    const line = addSegment(slide, f.map({ x: 0, y }), f.map({ x: f.catLen, y }));
    line.lineFormat.color = "#D9D9D9";
    line.lineFormat.weight = 0.5;
  }
}

type AxisScale = {
  min: number;
  max: number;
  yOf: (v: number) => number;
  fmt: (v: number) => string;
  ticks?: number[] | null;
};

/** The ticks a value axis labels: evenly stepped, distinct once printed, about 2.5 label heights apart. */
function axisTicks(f: LineFrame, scale: AxisScale): number[] {
  // think-cell ticks densely: about one label per two and a half label heights.
  // Under bars the labels sit side by side, so their width sets the spacing.
  const pitch = f.bar
    ? Math.max(
        f.fs * 2.5,
        ...[scale.min, scale.max].map((v) => textWidth(scale.fmt(v), f.fs) + f.fs),
      )
    : f.fs * 2.5;
  let target = Math.max(2, Math.floor(f.valLen / pitch));
  const distinct = (ts: number[]) => new Set(ts.map(scale.fmt)).size === ts.length;
  // Rounded labels must still step evenly: 2.5 steps printed without decimals read 23, 25, 28.
  const shown = (t: number) => parseShown(scale.fmt(t));
  const even = (ts: number[]) =>
    ts.every(
      (t, i) => i < 2 || Math.abs(shown(t) - 2 * shown(ts[i - 1]!) + shown(ts[i - 2]!)) < 1e-6,
    );
  const ok = (ts: number[]) => distinct(ts) && even(ts);
  while (target > 2 && !ok(niceTicks(scale.min, scale.max, target))) target--;
  return scale.ticks ?? niceTicks(scale.min, scale.max, target);
}
