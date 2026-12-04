import type { PptxComponent } from "@reductoai/pptx/components";
import { type MarkerShape, addMarker, segmentMeets } from "./lines.ts";
import { SCATTER_MARKER, addNativeBubbles, type Slide } from "./native-chart.ts";
import {
  chartFallback,
  type Datasheet,
  type Pt,
  type Rect,
  addLabel,
  boxesMeet,
  fmtVal,
  fitWrapped,
  fontSizeOf,
  isDark,
  noteDropped,
  textWidth as arialWidth,
  shrinkFloor,
  wrapLines,
} from "./shared.ts";

export type BubblePoint = {
  label: string;
  x: number;
  y: number;
  size: number;
  /** Group name mapped to a series color. */
  group: string;
};

/** A line across the plot: y values at its left and right ends, or x values at its bottom and top. */
export type Partition = { y: [number, number] } | { x: [number, number] };

export type QuadrantLabels = {
  topLeft?: string;
  topRight?: string;
  bottomLeft?: string;
  bottomRight?: string;
};

export type BubbleMatrixState = {
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  widthPt: number;
  heightPt: number;
  xAxisTitle: string;
  yAxisTitle: string;
  xPrefix?: string;
  xSuffix?: string;
  yPrefix?: string;
  ySuffix?: string;
  sizePrefix?: string;
  sizeSuffix?: string;
  /** What bubble area stands for, shown in the size legend (e.g. "ARR ($M)"). */
  sizeTitle?: string;
  /** The size legend's sample value, drawn to scale; null hides it (defaults to a round value near the largest). */
  sizeLegend?: number | null;
  /** Optional explicit quadrant split thresholds (defaults to midpoint of data). */
  xSplit?: number;
  ySplit?: number;
  quadrants?: QuadrantLabels;
  /** think-cell's partition lines across the plot, each tilted by its two end values. */
  partitions?: Partition[];
  /** "scatter": think-cell's Scatter chart, equal markers with a shape per group and no size key. */
  kind?: "bubble" | "scatter";
  /** think-cell's logarithmic scale per axis: decades evenly spaced, points at or below 0 hidden. */
  xLog?: boolean;
  yLog?: boolean;
  /** think-cell's gridlines: light rules across the plot at the value (horizontal) or x (vertical) ticks. */
  gridlines?: "horizontal" | "vertical" | "both";
  /** Draws think-cell's trendline: least squares with each point weighted by its bubble size. */
  trendline?: boolean;
  groups: { name: string; color: string; marker?: Exclude<MarkerShape, "none"> }[];
  points: BubblePoint[];
  datasheet?: Datasheet;
};

export const DEFAULT_BUBBLE_MATRIX: BubbleMatrixState = {
  widthPt: 864,
  heightPt: 392,
  xAxisTitle: "Relative Market Share (x)",
  yAxisTitle: "Annual Market Growth (%)",
  xSuffix: "x",
  ySuffix: "%",
  sizePrefix: "$",
  sizeSuffix: "M",
  sizeTitle: "ARR ($M)",
  xSplit: 1.0,
  ySplit: 15,
  quadrants: {
    topLeft: "Question Marks",
    topRight: "Stars",
    bottomLeft: "Dogs",
    bottomRight: "Cash Cows",
  },
  groups: [
    { name: "AI & Data", color: "#1F5FD6" },
    { name: "Core Cloud", color: "#8DB8F2" },
    { name: "Legacy On-Prem", color: "#D0D0D0" },
  ],
  points: [
    { label: "AI Copilot", x: 1.45, y: 34, size: 180, group: "AI & Data" },
    { label: "Data Mesh", x: 0.62, y: 28, size: 95, group: "AI & Data" },
    { label: "Core ERP", x: 1.72, y: 8, size: 320, group: "Core Cloud" },
    { label: "Cloud CRM", x: 1.25, y: 19, size: 210, group: "Core Cloud" },
    { label: "Workflow", x: 0.85, y: 18, size: 70, group: "Core Cloud" },
    { label: "On-Prem DB", x: 0.48, y: 4, size: 140, group: "Legacy On-Prem" },
  ],
};

/** A scatter chart: price against margin for a peer set, two groups. */
export const DEFAULT_SCATTER: BubbleMatrixState = {
  kind: "scatter",
  widthPt: 864,
  heightPt: 392,
  xAxisTitle: "Price index (market = 100)",
  yAxisTitle: "EBIT margin (%)",
  ySuffix: "%",
  trendline: true,
  groups: [
    { name: "Premium players", color: "#A61C1C" },
    { name: "Value players", color: "#4B5563" },
  ],
  points: [
    { label: "Northwind", x: 128, y: 18, size: 1, group: "Premium players" },
    { label: "Contoso", x: 121, y: 15, size: 1, group: "Premium players" },
    { label: "Fabrikam", x: 112, y: 14, size: 1, group: "Premium players" },
    { label: "Litware", x: 106, y: 9, size: 1, group: "Premium players" },
    { label: "Tailspin", x: 97, y: 8, size: 1, group: "Value players" },
    { label: "Adatum", x: 92, y: 6, size: 1, group: "Value players" },
    { label: "Proseware", x: 86, y: 4, size: 1, group: "Value players" },
    { label: "Woodgrove", x: 81, y: 5, size: 1, group: "Value players" },
  ],
};

const INK = "#000000";
const SHAPES = ["circle", "square", "diamond", "triangle"] as const;
const NATIVE = {
  circle: "Circle",
  square: "Square",
  diamond: "Diamond",
  triangle: "Triangle",
} as const;
const isScatter = (state: BubbleMatrixState) => state.kind === "scatter";
/** A scatter group's marker: its own, else the next shape in think-cell's cycle. */
const markerOf = (state: BubbleMatrixState, gi: number) =>
  state.groups[gi]?.marker ?? SHAPES[gi % SHAPES.length]!;
const TICK = 4;
/** Office's largest bubble spans a quarter of the plot's shorter side. */
const MAX_DIAMETER = 0.25;

type Axis = { min: number; max: number; step: number; decimals: number; log?: boolean };

/** The axis coordinate of a value: its log10 on a log axis. */
const tf = (a: Axis, v: number) => (a.log ? Math.log10(v) : v);

/** Powers of ten around the positive data plus the bubbles' reach, as think-cell's log axis. */
export function logAxis(lo: number, hi: number, padFrac: number, split?: number): Axis {
  if (!(lo > 0)) lo = hi > 0 ? hi : 1;
  if (!(hi >= lo)) hi = lo;
  const a = Math.log10(Math.min(lo, split && split > 0 ? split : Infinity));
  const b = Math.log10(Math.max(hi, split && split > 0 ? split : -Infinity));
  const pad = (b - a || 1) * padFrac;
  const e0 = Math.floor(a - pad + 1e-9);
  const e1 = Math.max(e0 + 1, Math.ceil(b + pad - 1e-9));
  return { min: 10 ** e0, max: 10 ** e1, step: 10, decimals: Math.max(0, -e0), log: true };
}

function niceStep(raw: number): number {
  const mag = 10 ** Math.floor(Math.log10(raw));
  const norm = raw / mag;
  return (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
}

/** Round ticks that cover the data plus the bubbles' reach, like think-cell's automatic axis. */
function niceAxis(lo: number, hi: number, pad: number, split?: number): Axis {
  const a = Math.min(lo - pad, split ?? Infinity);
  const b = Math.max(hi + pad, split ?? -Infinity);
  const step = niceStep(Math.max(1e-9, (b - a) / 5));
  const min = lo >= 0 && a < 0 ? 0 : Math.floor(a / step) * step;
  const max = Math.ceil(b / step) * step;
  const decimals = Math.max(0, -Math.floor(Math.log10(step) + 1e-9));
  return { min, max: max > min ? max : min + step, step, decimals };
}

function line(
  slide: Slide,
  box: { left: number; top: number; width: number; height: number },
  weight = 0.75,
) {
  const l = slide.shapes.addLine("Straight", box);
  l.lineFormat.color = INK;
  l.lineFormat.weight = weight;
}

/** Size-weighted least-squares fit of y on x, as think-cell's bubble trendline. */
export function weightedFit(points: BubblePoint[]): { slope: number; intercept: number } | null {
  let sw = 0;
  let sx = 0;
  let sy = 0;
  for (const p of points) {
    const w = p.size > 0 ? p.size : 0;
    sw += w;
    sx += w * p.x;
    sy += w * p.y;
  }
  if (sw <= 0) return null;
  const mx = sx / sw;
  const my = sy / sw;
  let sxx = 0;
  let sxy = 0;
  for (const p of points) {
    const w = p.size > 0 ? p.size : 0;
    sxx += w * (p.x - mx) ** 2;
    sxy += w * (p.x - mx) * (p.y - my);
  }
  if (sxx === 0) return null;
  const slope = sxy / sxx;
  return { slope, intercept: my - slope * mx };
}

/** The trendline's ends inside the plot, if it shows. */
function trendSegment(state: BubbleMatrixState, g: Plot): [Pt, Pt] | null {
  const pts = isScatter(state) ? state.points.map((p) => ({ ...p, size: 1 })) : state.points;
  const { xAxis, yAxis } = g;
  const fit = state.trendline
    ? weightedFit(pts.map((p) => ({ ...p, x: tf(xAxis, p.x), y: tf(yAxis, p.y) })))
    : null;
  if (!fit) return null;
  const at = (x: number) => fit.slope * x + fit.intercept;
  let x0 = tf(xAxis, xAxis.min);
  let x1 = tf(xAxis, xAxis.max);
  if (fit.slope !== 0) {
    const xa = (tf(yAxis, yAxis.min) - fit.intercept) / fit.slope;
    const xb = (tf(yAxis, yAxis.max) - fit.intercept) / fit.slope;
    x0 = Math.max(x0, Math.min(xa, xb));
    x1 = Math.min(x1, Math.max(xa, xb));
  }
  if (x1 <= x0) return null;
  return [
    { x: g.xOfT(x0), y: g.yOfT(at(x0)) },
    { x: g.xOfT(x1), y: g.yOfT(at(x1)) },
  ];
}

function drawTrendline(slide: Slide, state: BubbleMatrixState, g: Plot): void {
  const seg = trendSegment(state, g);
  if (!seg) return;
  const [{ x: ax, y: ay }, { x: bx, y: by }] = seg;
  const l = slide.shapes.addLine("Straight", {
    left: Math.min(ax, bx),
    top: Math.min(ay, by),
    width: Math.abs(bx - ax),
    height: Math.abs(by - ay),
  });
  if (ay > by) l.flip("Vertical");
  l.lineFormat.color = INK;
  l.lineFormat.weight = 1;
  l.name = "Trendline";
}

function dot(slide: Slide, cx: number, cy: number, r: number, color: string) {
  const e = slide.shapes.addGeometricShape("Ellipse", {
    left: cx - r,
    top: cy - r,
    width: r * 2,
    height: r * 2,
  });
  e.fill.setSolidColor(color);
  e.lineFormat.visible = false;
}

const textWidth = (text: string, size: number) => arialWidth(text, size) + 8;
const lineH = (size: number) => size * 1.2;
/** The size that sets `text` on one line in `width`, no smaller than 60% of `size`. */
const fitSize = (text: string, size: number, width: number) =>
  Math.max(
    shrinkFloor(size, 0.6),
    Math.min(size, (size * width) / Math.max(1, textWidth(text, size))),
  );

type Plot = {
  /** Label font size. */
  fs: number;
  plotX: number;
  plotY: number;
  plotW: number;
  plotH: number;
  plotR: number;
  plotB: number;
  yTickW: number;
  legendW: number;
  xAxis: Axis;
  yAxis: Axis;
  xOf: (v: number) => number;
  yOf: (v: number) => number;
  /** Positions from axis coordinates (log10 on a log axis). */
  xOfT: (t: number) => number;
  yOfT: (t: number) => number;
  radius: (size: number) => number;
  maxSize: number;
  /** Label boxes already placed inside the plot. */
  taken: Rect[];
  /** Partition lines and the trendline, which labels keep clear of. */
  strokes: [Pt, Pt][];
  /** Every bubble, which other bubbles' labels keep off. */
  discs: Disc[];
};

type Disc = Pt & { r: number };

function drawPartitions(slide: Slide, state: BubbleMatrixState, g: Plot): void {
  const { plotX, plotY, plotW, plotH, plotR, plotB, xOf, yOf } = g;
  // Partition lines and quadrant names.
  const shown = (v: number | undefined, a: Axis) => v !== undefined && (!a.log || v > 0);
  const sx = shown(state.xSplit, g.xAxis) ? xOf(state.xSplit!) : NaN;
  const sy = shown(state.ySplit, g.yAxis) ? yOf(state.ySplit!) : NaN;
  if (sx > plotX && sx < plotR) {
    line(slide, { left: sx, top: plotY, width: 0, height: plotH });
    g.strokes.push([
      { x: sx, y: plotY },
      { x: sx, y: plotB },
    ]);
  }
  if (sy > plotY && sy < plotB) {
    line(slide, { left: plotX, top: sy, width: plotW, height: 0 });
    g.strokes.push([
      { x: plotX, y: sy },
      { x: plotR, y: sy },
    ]);
  }
  for (const part of state.partitions ?? []) {
    const ends = partitionEnds(part, g);
    if (!ends) continue;
    const [a, b] = ends;
    const l = slide.shapes.addLine("Straight", {
      left: Math.min(a.x, b.x),
      top: Math.min(a.y, b.y),
      width: Math.abs(b.x - a.x),
      height: Math.abs(b.y - a.y),
    });
    if ((b.x - a.x) * (b.y - a.y) < 0) l.flip("Vertical");
    l.lineFormat.color = INK;
    l.lineFormat.weight = 0.75;
    g.strokes.push(ends);
  }
  const q = state.quadrants;
  const corner = (text: string | undefined, left: boolean, top: boolean) => {
    if (!text) return;
    // A name stays inside its quadrant, clear of the partition line.
    const inside = sx > plotX && sx < plotR ? (left ? sx - plotX : plotR - sx) : plotW / 2;
    const half = Math.max(20, inside - 8);
    // A narrow quadrant wraps its name to two lines before it shrinks.
    const fit = fitWrapped(text, g.fs, half, { maxLines: 2, floor: 6, bold: true });
    const size = fit.size;
    const longest = Math.max(...text.split(/\s+/).map((w) => arialWidth(w, size, true)));
    if (longest > half + 1)
      return noteDropped(
        text,
        { left: plotX, top: plotY, width: half, height: size },
        "quadrant too narrow",
      );
    const width = Math.min(half, fit.lines > 1 ? half : textWidth(text, size));
    const height = fit.lines * size * 1.2 + 5 - size * 0.2;
    const box = slideClear(
      g,
      {
        left: left ? plotX + 4 : plotR - 4 - width,
        top: top ? plotY + 2 : plotB - height - 2,
        width,
        height,
      },
      (left ? 1 : -1) * Math.max(0, half - width),
    );
    g.taken.push(box);
    addLabel(slide, text, box, {
      size,
      color: "#7F7F7F",
      bold: true,
      align: left ? "Left" : "Right",
      wrap: fit.lines > 1,
    });
  };
  corner(q?.topLeft, true, true);
  corner(q?.topRight, false, true);
  corner(q?.bottomLeft, true, false);
  corner(q?.bottomRight, false, false);
}

/** A partition's ends on the plot edges, clipped to the plot; null when it misses it. */
export function partitionEnds(part: Partition, g: Plot): [Pt, Pt] | null {
  const pts: [Pt, Pt] =
    "y" in part
      ? [
          { x: g.plotX, y: g.yOf(part.y[0]) },
          { x: g.plotR, y: g.yOf(part.y[1]) },
        ]
      : [
          { x: g.xOf(part.x[0]), y: g.plotB },
          { x: g.xOf(part.x[1]), y: g.plotY },
        ];
  return clipSegment(pts, { left: g.plotX, top: g.plotY, width: g.plotW, height: g.plotH });
}

/** Liang-Barsky clip of a segment to a box. */
function clipSegment([a, b]: [Pt, Pt], r: Rect): [Pt, Pt] | null {
  if (![a.x, a.y, b.x, b.y].every(Number.isFinite)) return null;
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  let t0 = 0;
  let t1 = 1;
  const edges: [number, number][] = [
    [-dx, a.x - r.left],
    [dx, r.left + r.width - a.x],
    [-dy, a.y - r.top],
    [dy, r.top + r.height - a.y],
  ];
  for (const [p, q] of edges) {
    if (p === 0) {
      if (q < 0) return null;
      continue;
    }
    const t = q / p;
    if (p < 0) t0 = Math.max(t0, t);
    else t1 = Math.min(t1, t);
  }
  if (t1 - t0 < 1e-6) return null;
  const at = (t: number) => ({ x: a.x + dx * t, y: a.y + dy * t });
  return [at(t0), at(t1)];
}

/** A quadrant name slides along its edge, at most `room` points, off the trendline and the bubbles. */
function slideClear(g: Plot, box: Rect, room: number): Rect {
  const cost = (b: Rect) =>
    g.strokes.filter(([a, c]) => segmentMeets(a, c, b)).length * 400 +
    g.discs.filter((d) => circleMeets(d, b)).length * 150;
  let best = { box, cost: cost(box) };
  const steps = Math.floor(Math.abs(room) / 6);
  for (let i = 1; i <= steps && best.cost > 0; i++) {
    const b = { ...box, left: box.left + Math.sign(room) * i * 6 };
    const c = cost(b) + i * 0.5;
    if (c < best.cost) best = { box: b, cost: c };
  }
  return best.box;
}

const tickText = (state: BubbleMatrixState, axis: Axis, v: number, x: boolean) => {
  const d = axis.log ? Math.max(0, -Math.floor(Math.log10(v) + 1e-9)) : axis.decimals;
  return x
    ? fmtVal(v, state.xPrefix ?? "", state.xSuffix ?? "", d)
    : fmtVal(v, state.yPrefix ?? "", state.ySuffix ?? "", d);
};

/** Tick values: every step, or each decade (with 2 and 5 when it spans one) on a log axis. */
export const axisValues = (a: Axis) => {
  const out: number[] = [];
  if (a.log) {
    const one = a.max / a.min <= 10.5;
    for (let d = a.min; d <= a.max * 1.001; d *= 10)
      for (const m of one ? [1, 2, 5] : [1]) if (d * m <= a.max * 1.001) out.push(d * m);
    return out;
  }
  for (let v = a.min; v <= a.max + a.step / 2; v += a.step) out.push(v);
  return out;
};

/** Light rules at the inner ticks of one or both axes, behind everything else. */
function drawGridlines(slide: Slide, state: BubbleMatrixState, g: Plot): void {
  const mode = state.gridlines;
  if (!mode) return;
  const rule = (box: { left: number; top: number; width: number; height: number }) => {
    const l = slide.shapes.addLine("Straight", box);
    l.lineFormat.color = "#D9D9D9";
    l.lineFormat.weight = 0.5;
  };
  if (mode !== "vertical")
    for (const v of axisValues(g.yAxis)) {
      const y = g.yOf(v);
      if (y > g.plotY + 0.5 && y < g.plotB - 0.5)
        rule({ left: g.plotX, top: y, width: g.plotW, height: 0 });
    }
  if (mode !== "horizontal")
    for (const v of axisValues(g.xAxis)) {
      const x = g.xOf(v);
      if (x > g.plotX + 0.5 && x < g.plotR - 0.5)
        rule({ left: x, top: g.plotY, width: 0, height: g.plotH });
    }
}

function drawAxes(slide: Slide, state: BubbleMatrixState, g: Plot): void {
  const { plotX, plotY, plotW, plotH, plotR, plotB, yTickW, xAxis, yAxis, xOf, yOf } = g;
  // Axes with outside ticks.
  line(slide, { left: plotX, top: plotY, width: 0, height: plotH });
  line(slide, { left: plotX, top: plotB, width: plotW, height: 0 });
  const xs = axisValues(xAxis);
  const pitch = plotW / Math.max(1, xs.length - 1);
  const xw = Math.max(...xs.map((v) => textWidth(tickText(state, xAxis, v, true), g.fs)));
  const every = Math.max(1, Math.ceil(xw / Math.max(1, pitch)));
  xs.forEach((v, i) => {
    const x = xOf(v);
    line(slide, { left: x, top: plotB, width: 0, height: TICK });
    if (i % every) return;
    const w = Math.min(xw, i === 0 ? 2 * x : xw);
    addLabel(
      slide,
      tickText(state, xAxis, v, true),
      { left: x - w / 2, top: plotB + TICK + 1, width: w, height: g.fs + 5 },
      { size: g.fs, color: INK, valign: "Top", wrap: false },
    );
  });
  const ys = axisValues(yAxis);
  const yEvery = Math.max(
    1,
    Math.ceil((g.fs + 2) / Math.max(1, plotH / Math.max(1, ys.length - 1))),
  );
  ys.forEach((v, i) => {
    const y = yOf(v);
    line(slide, { left: plotX - TICK, top: y, width: TICK, height: 0 });
    if (i % yEvery) return;
    addLabel(
      slide,
      tickText(state, yAxis, v, false),
      { left: 0, top: y - (g.fs + 5) / 2, width: yTickW, height: g.fs + 5 },
      { size: g.fs, color: INK, align: "Right", wrap: false },
    );
  });
  const yt = fitSize(state.yAxisTitle, g.fs, plotR);
  addLabel(
    slide,
    state.yAxisTitle,
    { left: 0, top: 0, width: plotR, height: plotY - (g.fs + 5) / 2 - 2 },
    { size: yt, color: INK, align: "Left", valign: "Bottom", wrap: false },
  );
  const xt = fitSize(state.xAxisTitle, g.fs, plotR);
  addLabel(
    slide,
    state.xAxisTitle,
    { left: 0, top: plotB + TICK + (g.fs + 5) + 2, width: plotR, height: g.fs + 5 },
    { size: xt, color: INK, align: "Right", valign: "Top", wrap: false },
  );
}

/** Bubbles as one native series per group, biggest first so small ones stay on top. */
function drawBubbles(slide: Slide, state: BubbleMatrixState, g: Plot): void {
  const groups = state.groups
    .map((grp) => ({
      ...grp,
      pts: state.points.filter((p) => p.group === grp.name).sort((a, b) => b.size - a.size),
    }))
    .filter((grp) => grp.pts.length > 0)
    .sort((a, b) => b.pts[0]!.size - a.pts[0]!.size);
  addNativeBubbles(
    slide,
    { left: g.plotX, top: g.plotY, width: g.plotW, height: g.plotH },
    groups.map((grp) => ({
      name: grp.name,
      color: grp.color,
      x: grp.pts.map((p) => tf(g.xAxis, p.x)),
      y: grp.pts.map((p) => tf(g.yAxis, p.y)),
      size: grp.pts.map((p) => Math.max(0, p.size)),
      ...(isScatter(state)
        ? {
            marker:
              NATIVE[
                markerOf(
                  state,
                  state.groups.findIndex((s) => s.name === grp.name),
                )
              ],
          }
        : {}),
    })),
    {
      xMin: tf(g.xAxis, g.xAxis.min),
      xMax: tf(g.xAxis, g.xAxis.max),
      yMin: tf(g.yAxis, g.yAxis.min),
      yMax: tf(g.yAxis, g.yAxis.max),
    },
  );
  const colorOf = new Map(state.groups.map((grp) => [grp.name, grp.color]));
  // Big bubbles first, then long names: their labels have the fewest good spots.
  const order = [...state.points].sort(
    (a, b) =>
      (isScatter(state) ? 0 : b.size - a.size) ||
      textWidth(b.label, g.fs) - textWidth(a.label, g.fs),
  );
  for (const pt of order) drawBubbleLabel(slide, pt, colorOf.get(pt.group) ?? "#1F5FD6", g);
}

const overlapArea = (a: Rect, b: Rect) =>
  Math.max(0, Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left)) *
  Math.max(0, Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top));

/** The name sits inside a bubble when it fits, else at the first free spot around it, kept in the plot. */
function drawBubbleLabel(slide: Slide, pt: BubblePoint, color: string, g: Plot): void {
  const cx = g.xOf(pt.x);
  const cy = g.yOf(pt.y);
  const r = g.radius(pt.size);
  const size = fitSize(pt.label, g.fs, g.plotW);
  const tw = Math.min(g.plotW, textWidth(pt.label, size));
  const h = size + 5;
  const inner = { left: cx - tw / 2, top: cy - h / 2, width: tw, height: h };
  if (tw <= 2 * r - 4 && h <= 2 * r && !g.taken.some((t) => boxesMeet(t, inner))) {
    const box = { left: cx - r, top: cy - h / 2, width: 2 * r, height: h };
    g.taken.push({ ...box, left: cx - tw / 2, width: tw });
    addLabel(slide, pt.label, box, { size, color: isDark(color) ? "#FFFFFF" : INK, wrap: false });
    return;
  }
  // A long name may wrap to two lines when that finds a freer spot.
  const one = { width: tw, height: h, cost: 0 };
  const shapes = [one];
  const words = pt.label.split(/\s+/);
  if (words.length > 1)
    shapes.push({ width: twoLineWidth(words, size) + 4, height: lineH(size) + h, cost: 30 });
  let best: Spot | null = null;
  for (const sh of shapes) {
    const spot = placeAround(g, { x: cx, y: cy }, r, sh.width, sh.height);
    if (!best || spot.cost + sh.cost < best.cost) best = { ...spot, cost: spot.cost + sh.cost };
  }
  g.taken.push(best!.box);
  addLabel(slide, pt.label, best!.box, { size, color: INK, align: best!.align });
}

/** The narrowest width that sets the words on two lines. */
function twoLineWidth(words: string[], size: number): number {
  let best = Infinity;
  for (let i = 1; i < words.length; i++) {
    const w = Math.max(
      textWidth(words.slice(0, i).join(" "), size),
      textWidth(words.slice(i).join(" "), size),
    );
    best = Math.min(best, w);
  }
  return best;
}

type Spot = { box: Rect; align: "Left" | "Right" | "Center"; cost: number };

/** Whether a circle covers part of a box. */
const circleMeets = (c: Disc, b: Rect) => {
  const dx = c.x - Math.max(b.left, Math.min(c.x, b.left + b.width));
  const dy = c.y - Math.max(b.top, Math.min(c.y, b.top + b.height));
  return dx * dx + dy * dy < c.r * c.r - 1;
};

/** How badly a label box sits: over other labels, across lines, over other bubbles. */
function spotCost(g: Plot, own: Pt, box: Rect): number {
  return (
    g.taken.reduce((s, t) => s + overlapArea(box, t), 0) * 100 +
    g.strokes.filter(([a, b]) => segmentMeets(a, b, box)).length * 400 +
    g.discs
      .filter((d) => d.x !== own.x || d.y !== own.y)
      .reduce((sum, d) => sum + discCost(d, box), 0)
  );
}

/** A label that grazes another bubble costs a little; one deep over its fill (hard to read) costs more than a line. */
function discCost(d: Disc, box: Rect): number {
  if (!circleMeets(d, box)) return 0;
  const deep = { x: d.x, y: d.y, r: d.r * 0.6 };
  return circleMeets(deep, box) ? 600 : 150;
}

/** The least crowded spot around a bubble, near or one gap further out, kept in the plot. */
function placeAround(g: Plot, c: Pt, r: number, tw: number, h: number): Spot {
  const clamp = (v: number, lo: number, hi: number) => Math.max(lo, Math.min(v, Math.max(lo, hi)));
  let best: Spot | null = null;
  for (const [ring, gap] of [3, g.fs * 1.5].entries()) {
    const R = r + gap;
    const d = R * 0.7;
    const spots: [number, number, Spot["align"]][] = [
      [c.x + R, c.y - h / 2, "Left"],
      [c.x - R - tw, c.y - h / 2, "Right"],
      [c.x - tw / 2, c.y - R - h, "Center"],
      [c.x - tw / 2, c.y + R, "Center"],
      [c.x + d, c.y - d - h, "Left"],
      [c.x - d - tw, c.y - d - h, "Right"],
      [c.x + d, c.y + d, "Left"],
      [c.x - d - tw, c.y + d, "Right"],
    ];
    for (const [i, [x, y, align]] of spots.entries()) {
      const box = {
        left: clamp(x, g.plotX + 1, g.plotR - tw),
        top: clamp(y, g.plotY, g.plotB - h),
        width: tw,
        height: h,
      };
      // A label pushed back into the plot must not slide over its own bubble.
      const own = circleMeets({ x: c.x, y: c.y, r }, box) ? 600 : 0;
      const cost =
        own + spotCost(g, c, box) + Math.abs(box.left - x) + Math.abs(box.top - y) + i + ring * 40;
      if (!best || cost < best.cost) best = { box, align, cost };
    }
  }
  return best!;
}

/** Legend group names word-wrap in this width. */
const legendRows = (state: BubbleMatrixState, fs: number, width: number) =>
  state.groups.map((grp) => wrapLines(grp.name, fs, width - 14 - 2));

function drawLegend(slide: Slide, state: BubbleMatrixState, g: Plot, W: number): void {
  const { plotY, plotR, legendW } = g;
  // Legend: round markers, then the size key.
  const lx = plotR + 20;
  let ly = plotY;
  const rows = legendRows(state, g.fs, legendW);
  state.groups.forEach((grp, i) => {
    const h = (rows[i]! - 1) * lineH(g.fs) + g.fs + 5;
    const at = { x: lx + 5, y: ly + (g.fs + 5) / 2 };
    if (isScatter(state)) addMarker(slide, at, markerOf(state, i), grp.color, SCATTER_MARKER);
    else dot(slide, at.x, at.y, 5, grp.color);
    addLabel(
      slide,
      grp.name,
      { left: lx + 14, top: ly, width: legendW - 14, height: h },
      { size: g.fs, color: INK, align: "Left", valign: "Top" },
    );
    ly += h + 3;
  });
  if (isScatter(state)) return;
  let sample = state.sizeLegend === undefined ? sizeKey(g.maxSize) : state.sizeLegend;
  if (sample === null || !(sample > 0)) return;
  const keyText = (v: number) => fmtVal(v, state.sizePrefix ?? "", state.sizeSuffix ?? "");
  // An automatic key steps down 5-2-1 until the bubble and its value fit beside the plot.
  const fits = (v: number) => lx + 2 * g.radius(v) + 4 + textWidth(keyText(v), g.fs * 0.6) <= W;
  if (state.sizeLegend === undefined)
    for (let i = 0; i < 12 && !fits(sample) && g.radius(sample) > 3; i++)
      sample = sizeKey(sample * 0.99);
  // think-cell's size legend: one bubble drawn to scale, its value to the right.
  const keyR = g.radius(sample);
  const cy = ly + 6 + keyR;
  dot(slide, lx + keyR, cy, keyR, state.groups[0]?.color ?? "#BFBFBF");
  const text = keyText(sample);
  const kx = lx + 2 * keyR + 4;
  const kw = Math.max(10, W - kx);
  addLabel(
    slide,
    text,
    { left: kx, top: cy - (g.fs + 5) / 2, width: kw, height: g.fs + 5 },
    { size: fitSize(text, g.fs, kw), color: INK, align: "Left", wrap: false },
  );
  if (state.sizeTitle) {
    const tw = Math.max(10, W - lx);
    addLabel(
      slide,
      state.sizeTitle,
      {
        left: lx,
        top: cy + keyR + 3,
        width: tw,
        height: (wrapLines(state.sizeTitle, g.fs, tw - 2) - 1) * lineH(g.fs) + g.fs + 5,
      },
      { size: g.fs, color: INK, align: "Left", valign: "Top" },
    );
  }
}

/** The largest 1, 2 or 5 times a power of ten that fits under `max`. */
export function sizeKey(max: number): number {
  if (!(max > 0)) return 1;
  const mag = 10 ** Math.floor(Math.log10(max));
  return [5, 2, 1].map((m) => m * mag).find((v) => v <= max) ?? mag;
}

/** Legend width from its longest name and the size key text, at most 30% of the chart. */
function legendWidth(state: BubbleMatrixState, fs: number): number {
  const names = state.groups.map((grp) => textWidth(grp.name, fs) + 14);
  const title = state.sizeTitle && !isScatter(state) ? textWidth(state.sizeTitle, fs) : 0;
  const longestWord = Math.max(
    0,
    ...state.groups.flatMap((grp) => grp.name.split(/\s+/).map((w) => textWidth(w, fs) + 14)),
  );
  return Math.max(
    60,
    Math.min(Math.max(...names, title, 60), Math.max(longestWord, state.widthPt * 0.3)),
  );
}

function layout(state: BubbleMatrixState, fs: number, yTickW: number): Plot {
  const W = state.widthPt;
  const H = state.heightPt;
  const legendW = Math.min(legendWidth(state, fs), Math.max(60, W * 0.3));
  const plotX = yTickW + TICK + 2;
  // The value-axis title clears the top tick label.
  const plotY = fs + 5 + 4 + (fs + 5) / 2;
  const plotW = Math.max(60, W - plotX - legendW - 20);
  const plotH = Math.max(60, H - plotY - TICK - (fs + 5) * 2 - 6);
  const plotR = plotX + plotW;
  const plotB = plotY + plotH;

  const pts = state.points;
  const maxSize = Math.max(1e-9, ...pts.map((p) => Math.max(0, p.size)));
  const maxR = isScatter(state) ? SCATTER_MARKER / 2 : (Math.min(plotW, plotH) * MAX_DIAMETER) / 2;
  const radius = (size: number) =>
    isScatter(state) ? maxR : Math.max(2, maxR * Math.sqrt(Math.max(0, size) / maxSize));
  const xs = pts.map((p) => p.x);
  const ys = pts.map((p) => p.y);
  const xLo = xs.length ? Math.min(...xs) : 0;
  const xHi = xs.length ? Math.max(...xs) : 1;
  const yLo = ys.length ? Math.min(...ys) : 0;
  const yHi = ys.length ? Math.max(...ys) : 1;
  const xFrac = maxR / Math.max(1, plotW - 2 * maxR);
  const yFrac = maxR / Math.max(1, plotH - 2 * maxR);
  const xAxis = state.xLog
    ? logAxis(xLo, xHi, xFrac, state.xSplit)
    : niceAxis(xLo, xHi, (xHi - xLo || 1) * xFrac, state.xSplit);
  const yAxis = state.yLog
    ? logAxis(yLo, yHi, yFrac, state.ySplit)
    : niceAxis(yLo, yHi, (yHi - yLo || 1) * yFrac, state.ySplit);
  const [x0, x1, y0, y1] = [xAxis.min, xAxis.max, yAxis.min, yAxis.max].map((v, i) =>
    tf(i < 2 ? xAxis : yAxis, v),
  ) as [number, number, number, number];
  const xOfT = (t: number) => plotX + ((t - x0) / (x1 - x0)) * plotW;
  const yOfT = (t: number) => plotB - ((t - y0) / (y1 - y0)) * plotH;
  const xOf = (v: number) => xOfT(tf(xAxis, v));
  const yOf = (v: number) => yOfT(tf(yAxis, v));
  return {
    fs,
    plotX,
    plotY,
    plotW,
    plotH,
    plotR,
    plotB,
    yTickW,
    legendW,
    xAxis,
    yAxis,
    xOf,
    yOf,
    xOfT,
    yOfT,
    radius,
    maxSize,
    taken: [],
    strokes: [],
    discs: [],
  };
}

/** Draws a think-cell bubble chart: black axes with round ticks, solid bubbles, labels beside them, legend on the right. */
export function renderBubble(slide: Slide, input: BubbleMatrixState): void {
  const state = {
    ...input,
    points: input.points.filter((p) => (!input.xLog || p.x > 0) && (!input.yLog || p.y > 0)),
  };
  const fs = fontSizeOf(state);
  const first = layout(state, fs, 44);
  // The value axis gutter fits its widest tick label.
  const yTickW = Math.max(
    16,
    ...axisValues(first.yAxis).map((v) => textWidth(tickText(state, first.yAxis, v, false), fs)),
  );
  const g = layout(state, fs, yTickW);
  const trend = trendSegment(state, g);
  if (trend) g.strokes.push(trend);
  g.discs = state.points.map((p) => ({ x: g.xOf(p.x), y: g.yOf(p.y), r: g.radius(p.size) }));
  drawGridlines(slide, state, g);
  drawPartitions(slide, state, g);
  drawAxes(slide, state, g);
  drawBubbles(slide, state, g);
  drawTrendline(slide, state, g);
  drawLegend(slide, state, g, state.widthPt);
}

export const bubbleMatrixComponent: PptxComponent<BubbleMatrixState> = {
  type: "reducto.bubble",
  fallback: (state) =>
    chartFallback(state, (slide) => {
      const frame = slide.shapes.addGeometricShape("Rectangle", {
        left: 0,
        top: 0,
        width: state.widthPt,
        height: state.heightPt,
      });
      frame.fill.clear();
      frame.lineFormat.visible = false;
      renderBubble(slide, state);
    }),
};
