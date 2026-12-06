import { isDark } from "../chart/theme.ts";
import type { PptxComponent } from "@reductoai/pptx/components";
import {
  EPS,
  MAX_ROUNDS,
  clearance,
  niceFloor,
  type Disc,
  type Domain,
  type Dropped,
  fitEntries,
  type Guide,
  type LabelSpec,
  type Mark,
  type Pt,
  type Rect,
  type Scale,
  type Scene,
  type Segment,
  COLORS,
  LABEL_COST,
  balanced,
  OFFICE,
  SPACE,
  STROKE,
  axis,
  bottom,
  breakMarks,
  broken,
  centred,
  clipSegment,
  dock,
  em,
  fit,
  inset,
  labelMarks,
  labelShapes,
  legend,
  line,
  lineHeight,
  lineWidth,
  linear,
  log,
  fitTicks,
  measure,
  placeFitting,
  rectAt,
  rectInDisc,
  right,
  scale,
  sliding,
  textMark,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import * as z from "zod";
import { MarkerShape } from "./column-state.ts";
import type { Slide } from "../chart/native.ts";
import { chartFallback, Datasheet, fmtVal, fontSizeOf } from "./shared.ts";

export const BubblePoint = z.strictObject({
  label: z.string(),
  x: z.number(),
  y: z.number(),
  /**
   * What the bubble's area stands for; required, above 0, on a bubble chart. A scatter draws equal markers and may
   * leave it out (its trendline then weights every point alike).
   */
  size: z.number().optional(),
  /** Group name mapped to a series color. */
  group: z.string(),
});
export type BubblePoint = z.infer<typeof BubblePoint>;

/** A partition end inside the plot: an [x, y] value pair, or a point's label so the end follows that point. */
export const PartitionEnd = z.union([z.tuple([z.number(), z.number()]), z.string()]);
export type PartitionEnd = z.infer<typeof PartitionEnd>;

const ValuePair = z.tuple([z.number(), z.number()]);
/** A line across the plot (y values at its left and right ends, or x values at its bottom and top), or between two ends. */
export const Partition = z.union([
  z.strictObject({ y: ValuePair }),
  z.strictObject({ x: ValuePair }),
  z.strictObject({ from: PartitionEnd, to: PartitionEnd }),
]);
export type Partition = z.infer<typeof Partition>;

export const QuadrantLabels = z.strictObject({
  topLeft: z.string().optional(),
  topRight: z.string().optional(),
  bottomLeft: z.string().optional(),
  bottomRight: z.string().optional(),
});
export type QuadrantLabels = z.infer<typeof QuadrantLabels>;

export const BubbleMatrixState = z.strictObject({
  /** What a bubble's size scales: its area (default) or its diameter. */
  sizeMeasure: z.enum(["area", "diameter"]).optional(),
  /** Labels of points drawn in front of the others. */
  front: z.array(z.string()).optional(),
  /** Group names left out of the legend. */
  legendHidden: z.array(z.string()).optional(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  widthPt: z.number(),
  heightPt: z.number(),
  xAxisTitle: z.string(),
  yAxisTitle: z.string(),
  xPrefix: z.string().optional(),
  xSuffix: z.string().optional(),
  yPrefix: z.string().optional(),
  ySuffix: z.string().optional(),
  sizePrefix: z.string().optional(),
  sizeSuffix: z.string().optional(),
  /** What bubble area stands for, shown in the size legend (e.g. "ARR ($M)"). */
  sizeTitle: z.string().optional(),
  /** The size legend's sample value, drawn to scale; null hides it (defaults to a round value near the largest). */
  sizeLegend: z.number().nullable().optional(),
  /** Optional explicit quadrant split thresholds (defaults to midpoint of data). */
  xSplit: z.number().optional(),
  ySplit: z.number().optional(),
  quadrants: QuadrantLabels.optional(),
  /** Partition lines across the plot, each tilted by its two end values. */
  partitions: z.array(Partition).optional(),
  /** "scatter": a scatter chart, equal markers with a shape per group and no size key. */
  kind: z.enum(["bubble", "scatter"]).optional(),
  /** A logarithmic scale per axis: decades evenly spaced, points at or below 0 hidden. */
  xLog: z.boolean().optional(),
  yLog: z.boolean().optional(),
  /** Gridlines: light rules across the plot at the value (horizontal) or x (vertical) ticks. */
  gridlines: z.enum(["horizontal", "vertical", "both"]).optional(),
  /** The side the value-axis tick labels stand on, left by default. */
  yLabelSide: z.enum(["left", "right"]).optional(),
  /** Fixed value-axis ends; one left out stays automatic, and dropping both fits the scale to the data. */
  yMin: z.number().optional(),
  yMax: z.number().optional(),
  /** Fixed x-axis ends, as yMin and yMax: one left out stays automatic, and dropping both fits the scale to the data. */
  xMin: z.number().optional(),
  xMax: z.number().optional(),
  /** A value-axis break: values from `from` to `to` share a short gap, so an outlier stays on the plot. */
  yBreak: z.strictObject({ from: z.number(), to: z.number() }).optional(),
  /** Draws a trendline: least squares with each point weighted by its bubble size. */
  trendline: z.boolean().optional(),
  /** Bubble size as a percent of Office's default (87 by default). */
  bubbleScale: z.number().optional(),
  /** The series legend; shown by default only when there is more than one group. */
  legend: z.boolean().optional(),
  groups: z.array(
    z.strictObject({
      name: z.string(),
      color: z.string(),
      marker: MarkerShape.exclude(["none"]).optional(),
    }),
  ),
  points: z.array(BubblePoint),
  datasheet: Datasheet.optional(),
});
export type BubbleMatrixState = z.infer<typeof BubbleMatrixState>;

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
    { label: "Northwind", x: 128, y: 18, group: "Premium players" },
    { label: "Contoso", x: 121, y: 15, group: "Premium players" },
    { label: "Fabrikam", x: 112, y: 14, group: "Premium players" },
    { label: "Litware", x: 106, y: 9, group: "Premium players" },
    { label: "Tailspin", x: 97, y: 8, group: "Value players" },
    { label: "Adatum", x: 92, y: 6, group: "Value players" },
    { label: "Proseware", x: 86, y: 4, group: "Value players" },
    { label: "Woodgrove", x: 81, y: 5, group: "Value players" },
  ],
};


const isScatter = (state: BubbleMatrixState) => state.kind === "scatter";
const SHAPES = ["circle", "square", "diamond", "triangle"] as const;
const NATIVE = { circle: "Circle", square: "Square", diamond: "Diamond", triangle: "Triangle" } as const;
/** A scatter group's marker: its own, else the next shape in the cycle. */
const markerOf = (state: BubbleMatrixState, gi: number) =>
  state.groups[gi]?.marker ?? SHAPES[gi % SHAPES.length]!;
const showsLegend = (state: BubbleMatrixState) => state.legend ?? state.groups.length > 1;
const scaleOf = (state: BubbleMatrixState) =>
  Math.max(0, Math.min(OFFICE.bubbleScaleMax, state.bubbleScale ?? OFFICE.bubbleScale));
const pointKey = (i: number) => `point:${i}`;
/** A point's size; a scatter point without one counts as 1. */
const sizeOf = (p: BubblePoint) => p.size ?? 1;

/** Size-weighted least-squares fit of y on x, for the bubble trendline. */
export function weightedFit(points: BubblePoint[]): { slope: number; intercept: number } | null {
  const w = (p: BubblePoint) => Math.max(0, sizeOf(p));
  const sw = points.reduce((s, p) => s + w(p), 0);
  if (sw <= 0) return null;
  const mx = points.reduce((s, p) => s + w(p) * p.x, 0) / sw;
  const my = points.reduce((s, p) => s + w(p) * p.y, 0) / sw;
  const sxx = points.reduce((s, p) => s + w(p) * (p.x - mx) ** 2, 0);
  const sxy = points.reduce((s, p) => s + w(p) * (p.x - mx) * (p.y - my), 0);
  if (sxx === 0) return null;
  return { slope: sxy / sxx, intercept: my - (sxy / sxx) * mx };
}


/** Series in drawing order: big bubbles behind small ones, and the points named in `front` last. */
function drawGroups(state: BubbleMatrixState) {
  const front = new Set(state.front ?? []);
  const rank = (p: BubblePoint) => (front.has(p.label) ? 1 : 0);
  return state.groups
    .map((grp, gi) => ({
      ...grp,
      gi,
      pts: state.points
        .map((p, i) => ({ p, i }))
        .filter(({ p }) => p.group === grp.name)
        .sort((a, b) => rank(a.p) - rank(b.p) || sizeOf(b.p) - sizeOf(a.p)),
    }))
    .filter((grp) => grp.pts.length > 0)
    .sort(
      (a, b) =>
        Math.max(...a.pts.map((x) => rank(x.p))) - Math.max(...b.pts.map((x) => rank(x.p))) ||
        sizeOf(b.pts[0]!.p) - sizeOf(a.pts[0]!.p),
    );
}

/** The points in the order PowerPoint paints them; the last is in front. */
export function bubbleDrawOrder(state: BubbleMatrixState): BubblePoint[] {
  return drawGroups(state).flatMap((grp) => grp.pts.map((x) => x.p));
}

/** A partition's ends on the plot, clipped to it; null when it misses. */
export function partitionEnds(
  part: Partition,
  plot: Rect,
  x: (v: number) => number,
  y: (v: number) => number,
  points: BubblePoint[] = [],
): Segment | null {
  const at = (end: PartitionEnd): Pt => {
    const p = typeof end === "string" ? points.find((q) => q.label === end) : null;
    const [vx, vy] = p ? [p.x, p.y] : Array.isArray(end) ? end : [NaN, NaN];
    return { x: x(vx), y: y(vy) };
  };
  const seg: Segment =
    "from" in part
      ? [at(part.from), at(part.to)]
      : "y" in part
        ? [
            { x: plot.left, y: y(part.y[0]) },
            { x: right(plot), y: y(part.y[1]) },
          ]
        : [
            { x: x(part.x[0]), y: bottom(plot) },
            { x: x(part.x[1]), y: plot.top },
          ];
  return clipSegment(seg, plot);
}

type Axes = { x: Scale; y: Scale; radius: (size: number) => number };

/** Scales for a plot: each axis holds every bubble whole, ticks spaced by their measured labels. */
function axesFor(state: BubbleMatrixState, plot: Rect, fs: number): Axes {
  const pts = state.points;
  const maxSize = Math.max(0, ...pts.map((p) => sizeOf(p)));
  const maxR = isScatter(state)
    ? OFFICE.markerSize / 2
    : (Math.min(plot.width, plot.height) * OFFICE.bubbleDiameter * scaleOf(state)) / 100 / 2;
  const radius = (size: number) => {
    if (isScatter(state)) return maxR;
    const k = maxSize > 0 ? Math.max(0, size) / maxSize : 0;
    return maxR * (state.sizeMeasure === "diameter" ? k : Math.sqrt(k));
  };
  const reach = pts.map((p) => radius(sizeOf(p)));
  const space = em(fs, SPACE.tickSpace);
  const one = (
    data: number[],
    len: number,
    isLog: boolean | undefined,
    label: (d: Domain) => number,
    opts: { min?: number; max?: number; brk?: { from: number; to: number } } = {},
  ): Domain => {
    // With no points the axis shows 0 to 1.
    const vs = data.length ? data : [0, 1];
    // lo and hi are in the axis's own units: log10 of the value on a log axis, the value otherwise.
    const own = isLog ? Math.log10 : (v: number) => v;
    const make = (lo: number, hi: number, n: number) =>
      isLog
        ? log(10 ** lo, 10 ** hi, opts)
        : opts.brk
          ? broken(lo, hi, opts.brk, n, len, em(fs, SPACE.breakGap))
          : linear(lo, hi, n, { zero: Math.min(...vs) >= 0, min: opts.min, max: opts.max });
    // Tick labels widen with the ticks they label: settle on a count whose labels fit.
    const ticked = (lo: number, hi: number) => fitTicks((n) => make(lo, hi, n), len, label, space);
    // Widen the range until every bubble lies whole inside the domain it produces.
    let [lo, hi] = [Math.min(...vs.map(own)), Math.max(...vs.map(own))];
    let d = ticked(lo, hi);
    for (let round = 0; round < MAX_ROUNDS; round++) {
      const [t0, t1] = [d.t(d.min), d.t(d.max)];
      const unit = (t1 - t0) / len;
      const under = t0 - Math.min(...vs.map((v, i) => d.t(v) - (reach[i] ?? 0) * unit));
      const over = Math.max(...vs.map((v, i) => d.t(v) + (reach[i] ?? 0) * unit)) - t1;
      if (under <= EPS && over <= EPS) break;
      lo = Math.min(lo, own(d.min) - Math.max(0, under));
      hi = Math.max(hi, own(d.max) + Math.max(0, over));
      d = ticked(lo, hi);
    }
    return d;
  };
  const xd = one(
    pts.map((p) => p.x),
    plot.width,
    state.xLog,
    (d) => Math.max(...d.ticks.map((v) => lineWidth(tick(state, "x", v, d), { size: fs }))),
    { min: state.xMin, max: state.xMax },
  );
  const yd = one(pts.map((p) => p.y), plot.height, state.yLog, () => lineHeight(fs), {
    min: state.yMin,
    max: state.yMax,
    brk: state.yLog ? undefined : state.yBreak,
  });
  return {
    x: scale(xd, plot.left, right(plot)),
    y: scale(yd, bottom(plot), plot.top),
    radius,
  };
}

const tick = (state: BubbleMatrixState, axis: "x" | "y", v: number, d: Domain) =>
  axis === "x"
    ? fmtVal(v, state.xPrefix ?? "", state.xSuffix ?? "", d.decimals)
    : fmtVal(v, state.yPrefix ?? "", state.ySuffix ?? "", d.decimals);

/** The legend column: series names, then the size key (one bubble to scale, its value beside it, the title under). */
function legendColumn(state: BubbleMatrixState, fs: number, maxWidth: number) {
  const items = showsLegend(state)
    ? state.groups.flatMap((g, gi) =>
        state.legendHidden?.includes(g.name)
          ? []
          : [{ text: g.name, color: g.color, swatch: isScatter(state) ? markerOf(state, gi) : ("circle" as const) }],
      )
    : [];
  const series = legend(items, fs, maxWidth);
  const gap = em(fs, SPACE.gap);
  const pad = em(fs, SPACE.pad);
  const keyText = (v: number) => fmtVal(v, state.sizePrefix ?? "", state.sizeSuffix ?? "");
  const maxSize = Math.max(0, ...state.points.map((p) => sizeOf(p)));
  const keyed = !isScatter(state) && (state.sizeLegend != null || !!state.sizeTitle);
  const key = (radius: (s: number) => number) => {
    let sample = state.sizeLegend === undefined ? niceFloor(maxSize) : state.sizeLegend;
    if (!keyed || sample === null || !(sample > 0)) return null;
    const widthOf = (v: number) => 2 * radius(v) + pad + lineWidth(keyText(v), { size: fs });
    // An automatic key steps down 5-2-1 until it fits the column.
    while (state.sizeLegend === undefined && widthOf(sample) > maxWidth && niceFloor(sample, true) < sample)
      sample = niceFloor(sample, true);
    const r = radius(sample);
    const value = measure(keyText(sample), { size: fs });
    const title = state.sizeTitle ? measure(state.sizeTitle, { size: fs }, maxWidth) : null;
    const height = Math.max(2 * r, value.height) + (title ? pad + title.height : 0);
    return { sample, r, value, title, height, width: Math.max(widthOf(sample), title?.width ?? 0) };
  };
  const size = (radius: (s: number) => number) => {
    const k = key(radius);
    const width = Math.max(series.width, k?.width ?? 0);
    return { width, height: series.height + (k ? (series.height ? gap : 0) + k.height : 0) };
  };
  const marks = (at: Pt, radius: (s: number) => number): Mark[] => {
    const k = key(radius);
    const out = series.marks(at);
    if (!k) return out;
    const top = at.y + (series.height ? series.height + gap : 0);
    const cy = top + Math.max(2 * k.r, k.value.height) / 2;
    const color = state.groups[0]?.color ?? COLORS.fallback;
    out.push({ kind: "disc", role: "size-key", key: "size-key", disc: { x: at.x + k.r, y: cy, r: k.r }, fill: color });
    out.push(textMark(k.value, { x: at.x + 2 * k.r + pad, y: cy }, 0, 0.5, { color: COLORS.ink, align: "left" }, "size-key", "size-key"));
    if (k.title)
      out.push(
        textMark(k.title, { x: at.x, y: top + Math.max(2 * k.r, k.value.height) + pad }, 0, 0, { color: COLORS.ink, align: "left" }, "size-title", "size-key"),
      );
    return out;
  };
  return { size, marks, shown: items.length > 0 || keyed };
}

/** The candidates of a quadrant name: in its corner, sliding along its edge toward the split, on one or two lines. */
function quadrantSpec(
  text: string,
  corner: { left: boolean; top: boolean },
  quad: Rect,
  fs: number,
): LabelSpec {
  const pad = em(fs, SPACE.pad);
  const room = quad.width - 2 * pad;
  const candidates = labelShapes(text, { size: fs, bold: true })
    .filter((m) => m.width <= room && m.height <= quad.height - 2 * pad)
    .flatMap((m) => {
      const left = corner.left ? quad.left + pad : right(quad) - pad - m.width;
      const top = corner.top ? quad.top + pad : bottom(quad) - pad - m.height;
      const start = { box: rectAt(left, top, m.width, m.height), text: m, align: corner.left ? "left" : "right", cost: em(fs, LABEL_COST.shape * m.rank) } as const;
      return sliding(start, (corner.left ? 1 : -1) * (room - m.width), 0, em(fs, SPACE.gap));
    });
  const m = measure(text, { size: fs, bold: true });
  const home = rectAt(corner.left ? quad.left + pad : right(quad) - pad - m.width, corner.top ? quad.top + pad : bottom(quad) - pad - m.height, m.width, m.height);
  return { id: `quadrant:${corner.top ? "t" : "b"}${corner.left ? "l" : "r"}`, text, role: "quadrant", color: COLORS.muted, bold: true, priority: 1, candidates, home };
}

/** A point's name: inside its bubble when it fits there clear of lines, else beside it or out on a leader. */
function pointSpec(p: BubblePoint, i: number, disc: Disc, fill: string, fs: number, lines: (id: string) => number): LabelSpec {
  const id = `${pointKey(i)}:${p.label}`;
  const text = balanced(p.label, { size: fs }, lines(id)) ?? measure(p.label, { size: fs });
  const inside = { ...centred(disc, text), color: isDark(fill) ? COLORS.onDark : COLORS.ink };
  const candidates = rectInDisc(inside.box, disc) ? [inside] : [];
  return { id, text: p.label, key: pointKey(i), color: COLORS.ink, candidates, point: { at: disc, text } };
}

/** A bubble or scatter chart as a scene: framed plot, native bubbles, axes, legend, placed labels. */
export function bubbleScene(input: BubbleMatrixState): Scene {
  const state = {
    ...input,
    points: input.points.filter((p) => (!input.xLog || p.x > 0) && (!input.yLog || p.y > 0)),
  };
  const fs = fontSizeOf(state);
  const W = state.widthPt;
  const H = state.heightPt;
  const frame = rectAt(0, 0, W, H);
  const dropped: Dropped[] = [];
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const sideMax = (W * (1 - SPACE.plotShare)) / 2;
  const yRight = state.yLabelSide === "right";

  let cache: { plot: Rect; axes: Axes } | null = null;
  const axesOf = (plot: Rect) => {
    if (!cache || JSON.stringify(cache.plot) !== JSON.stringify(plot)) cache = { plot, axes: axesFor(state, plot, fs) };
    return cache.axes;
  };
  const xAxis = axis({ side: "bottom", fontSize: fs, scaleFor: (p) => axesOf(p).x, format: (v, s) => tick(state, "x", v, s) });
  const yAxis = axis({ side: yRight ? "right" : "left", fontSize: fs, scaleFor: (p) => axesOf(p).y, format: (v, s) => tick(state, "y", v, s) });
  const col = legendColumn(state, fs, sideMax);
  const yTitle = state.yAxisTitle ? (fit(state.yAxisTitle, { size: fs }, W) ?? measure(state.yAxisTitle, { size: fs })) : null;
  const xTitleM = state.xAxisTitle ? measure(state.xAxisTitle, { size: fs }) : null;

  // The legend column keeps clear of the last x tick label, which hangs past the plot's right end.
  const legendGap = (p: Rect) => (yRight ? gap : Math.max(gap, xAxis.guide.overhang!(p)[1] + clearance(fs).x));
  // An x title beside the axis keeps clear of the end tick label on its side.
  const titleGap = (p: Rect) => Math.max(gap, xAxis.guide.overhang!(p)[yRight ? 0 : 1] + clearance(fs).x);
  const legendGuide: Guide = {
    side: "right",
    layer: yRight ? 1 : 0,
    size: (p) => (col.shown ? legendGap(p) + col.size(axesOf(p).radius).width : 0),
  };
  const solve = (beside: boolean) => {
    const xTitle = xTitleM && !beside ? (fit(state.xAxisTitle, { size: fs }, W) ?? xTitleM) : xTitleM;
    const guides: Guide[] = [
      legendGuide,
      xAxis.guide,
      yAxis.guide,
      {
        side: "top",
        size: (p) => (yTitle ? yTitle.height + pad + (yRight ? 0 : yAxis.guide.overhang!(p)[0]) : 0),
      },
      beside
        ? {
            side: yRight ? "left" : "right",
            size: (p) => titleGap(p) + xTitleM!.width,
          }
        : { side: "bottom", layer: 1, size: () => xTitle?.height ?? 0 },
    ];
    return { docked: dock(frame, guides, pad), xTitle };
  };
  const besideOk = !!xTitleM && xTitleM.width <= sideMax;
  let { docked, xTitle } = solve(besideOk);
  let beside = besideOk;
  if (beside && !yRight && col.shown) {
    const p = docked.plot;
    const legendBottom = p.top + col.size(axesOf(p).radius).height;
    if (legendBottom + pad > bottom(p) - xTitleM!.height / 2) ({ docked, xTitle } = solve((beside = false)));
  }
  const plot = docked.plot;
  const { x, y, radius } = axesOf(plot);
  const marks: Mark[] = [];
  const grid = { color: COLORS.ink, weight: STROKE.grid };
  const inner = (pos: number, lo: number, hi: number) => pos > lo + STROKE.axis && pos < hi - STROKE.axis;
  if (state.gridlines && state.gridlines !== "vertical")
    for (const v of y.ticks)
      if (inner(y.map(v), plot.top, bottom(plot)))
        marks.push(line({ x: plot.left, y: y.map(v) }, { x: right(plot), y: y.map(v) }, "grid", grid));
  if (state.gridlines && state.gridlines !== "horizontal")
    for (const v of x.ticks)
      if (inner(x.map(v), plot.left, right(plot)))
        marks.push(line({ x: x.map(v), y: plot.top }, { x: x.map(v), y: bottom(plot) }, "grid", grid));

  // Quadrant splits, partitions and the zero line: soft lines labels keep off.
  const shown = (v: number | undefined, s: Scale) => v !== undefined && (!s.log || v > 0);
  const sx = shown(state.xSplit, x) ? x.map(state.xSplit!) : NaN;
  const sy = shown(state.ySplit, y) ? y.map(state.ySplit!) : NaN;
  if (inner(sx, plot.left, right(plot))) marks.push(line({ x: sx, y: plot.top }, { x: sx, y: bottom(plot) }, "partition"));
  if (inner(sy, plot.top, bottom(plot))) marks.push(line({ x: plot.left, y: sy }, { x: right(plot), y: sy }, "partition"));
  for (const part of state.partitions ?? []) {
    const seg = partitionEnds(part, plot, x.map, y.map, state.points);
    if (seg) marks.push(line(seg[0], seg[1], "partition"));
  }
  if (!y.log && y.min < 0 && y.max > 0) marks.push(line({ x: plot.left, y: y.map(0) }, { x: right(plot), y: y.map(0) }, "zero"));

  const corners = [plot.left, right(plot)].flatMap((cx) => [plot.top, bottom(plot)].map((cy) => ({ x: cx, y: cy })));
  const [tl, bl, tr, br] = corners as [Pt, Pt, Pt, Pt];
  for (const [a, b] of [[tl, tr], [tr, br], [br, bl], [bl, tl]] as const) marks.push({ ...line(a, b, "frame"), obstacle: "none" });
  const yMarks = yAxis.marks(plot);
  const yBoxes = yMarks.flatMap((m) => (m.kind === "text" ? [m.box] : []));
  marks.push(...xAxis.marks(plot, yBoxes), ...yMarks);
  if (y.cut) marks.push(...breakMarks(plot.left, y.mapT(y.cut.from + y.cut.gap / 2), em(fs, SPACE.breakGap)));

  // Bubbles: one native series per group; the discs it draws are what labels keep off.
  const groups = drawGroups(state);
  const discs = state.points.map((p, i): Disc => ({ x: x.map(p.x), y: y.map(p.y), r: radius(sizeOf(p)) }));
  const colorOf = (p: BubblePoint) => state.groups.find((g) => g.name === p.group)?.color ?? COLORS.fallback;
  marks.push({
    kind: "native",
    role: "bubbles",
    plot,
    chart: {
      type: "bubble",
      series: groups.map((grp) => ({
        name: grp.name,
        color: grp.color,
        x: grp.pts.map(({ p }) => x.t(p.x)),
        y: grp.pts.map(({ p }) => y.t(p.y)),
        size: grp.pts.map(({ p }) => (state.sizeMeasure === "diameter" ? Math.max(0, sizeOf(p)) ** 2 : Math.max(0, sizeOf(p)))),
        ...(isScatter(state) ? { marker: NATIVE[markerOf(state, grp.gi)] } : {}),
      })),
      axes: { xMin: x.t(x.min), xMax: x.t(x.max), yMin: y.t(y.min), yMax: y.t(y.max), bubbleScale: scaleOf(state) },
    },
    drawn: groups.flatMap((grp) =>
      grp.pts.map(({ p, i }): Mark =>
        isScatter(state)
          ? { kind: "marker", role: "bubble", key: pointKey(i), at: discs[i]!, shape: markerOf(state, grp.gi), size: OFFICE.markerSize, color: grp.color }
          : { kind: "disc", role: "bubble", key: pointKey(i), disc: discs[i]!, fill: grp.color },
      ),
    ),
  });

  const fitLine = state.trendline
    ? weightedFit(
        state.points.map((p) => ({ ...p, x: x.t(p.x), y: y.t(p.y), size: isScatter(state) ? 1 : sizeOf(p) })),
      )
    : null;
  if (fitLine) {
    const at = (px: number): Pt => ({ x: px, y: y.mapT(fitLine.slope * x.invertT(px) + fitLine.intercept) });
    const seg = clipSegment([at(plot.left), at(right(plot))], plot);
    if (seg) marks.push({ ...line(seg[0], seg[1], "trend", { color: COLORS.ink, weight: STROKE.trend }), name: "Trendline" });
  }

  // Axis titles: the y title over its axis, the x title beside the axis end or under the tick labels.
  if (yTitle)
    marks.push(textMark(yTitle, { x: Math.max(yTitle.width / 2, Math.min(W - yTitle.width / 2, plot.left)), y: plot.top - (yRight ? pad : pad + yAxis.guide.overhang!(plot)[0]) }, 0.5, 1, { color: COLORS.ink }, "axis-title", "y"));
  if (xTitle && beside)
    marks.push(
      yRight
        ? textMark(xTitle, { x: plot.left - titleGap(plot), y: bottom(plot) }, 1, 0.5, { color: COLORS.ink, align: "right" }, "axis-title", "x")
        : textMark(xTitle, { x: right(plot) + titleGap(plot), y: bottom(plot) }, 0, 0.5, { color: COLORS.ink, align: "left" }, "axis-title", "x"),
    );
  else if (xTitle) marks.push(textMark(xTitle, { x: Math.min(W, right(plot)), y: H }, 1, 1, { color: COLORS.ink, align: "right" }, "axis-title", "x"));

  if (col.shown) {
    const slot = docked.slots[0]!;
    const entries = fitEntries(col.marks({ x: slot.left + legendGap(plot), y: plot.top }, radius), frame, "no room in the legend column");
    marks.push(...entries.marks);
    dropped.push(...entries.dropped);
  }

  // Labels: quadrant names and point names, placed together inside the plot.
  const bounds = inset(plot, STROKE.axis);
  const q = state.quadrants ?? {};
  const half = (left: boolean, top: boolean) => {
    const xs = inner(sx, plot.left, right(plot)) ? sx : plot.left + plot.width / 2;
    const ys = inner(sy, plot.top, bottom(plot)) ? sy : plot.top + plot.height / 2;
    return rectAt(left ? plot.left : xs, top ? plot.top : ys, left ? xs - plot.left : right(plot) - xs, top ? ys - plot.top : bottom(plot) - ys);
  };
  const quadrants = ([["topLeft", true, true], ["topRight", false, true], ["bottomLeft", true, false], ["bottomRight", false, false]] as const).flatMap(
    ([k, left, top]) => (q[k] ? [quadrantSpec(q[k]!, { left, top }, inset(half(left, top), STROKE.axis), fs)] : []),
  );
  const placed = placeFitting(
    (size, lines) => [...quadrants, ...state.points.map((p, i) => pointSpec(p, i, discs[i]!, colorOf(p), size, lines))],
    marks,
    bounds,
    fs,
  );
  marks.push(...labelMarks(placed));
  return { width: W, height: H, marks, dropped: [...dropped, ...placed.dropped] };
}

/** Draws a bubble or scatter chart. */
export function renderBubble(slide: Slide, state: BubbleMatrixState): void {
  emit(bubbleScene(state), slide);
}

export const bubbleMatrixComponent: PptxComponent<BubbleMatrixState> = {
  type: "reducto.bubble",
  fallback: (state) => chartFallback(state, (slide) => renderBubble(slide, state)),
};
