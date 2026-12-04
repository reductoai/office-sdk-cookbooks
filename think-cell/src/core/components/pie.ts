import type { PptxComponent } from "@reductoai/pptx/components";
import type { Slide } from "./native-chart.ts";
import {
  chartFallback,
  type ConnectPoint,
  type Datasheet,
  type Pt,
  addLabel,
  addSegment,
  fmtVal,
  fontSizeOf,
  isDark,
  shrinkFloor,
  textWidth,
  wrapLines,
} from "./shared.ts";

export type PieSlice = { label: string; value: number; color?: string };

/** think-cell's Slice Order menu: sheet order either way round, or sorted clockwise. */
export type PieOrder = "sheet-cw" | "sheet-ccw" | "asc-cw" | "desc-cw";

export type PieState = {
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  widthPt: number;
  heightPt: number;
  slices: PieSlice[];
  /** Hole diameter as a percent of the pie; 0 draws a pie, 10–90 a doughnut. */
  holePct: number;
  order: PieOrder;
  /** Where the first slice starts, in degrees clockwise from 12 o'clock. */
  rotation: number;
  labelContent: "percent" | "value" | "both";
  /** Category names beside their slices, in a legend, or hidden. */
  categories: "outside" | "legend" | "none";
  /** Text in the doughnut hole. */
  title?: string;
  /** The label of the slice pulled out of the pie. */
  pulled?: string;
  /** Slice colours in order, reused when there are more slices. */
  colors: string[];
  unitPrefix?: string;
  unitSuffix?: string;
  decimals?: number;
  /** The datasheet runs categories down column A, think-cell's Transpose Rows and Columns. */
  transposed?: boolean;
  datasheet?: Datasheet;
};

export const DEFAULT_PIE: PieState = {
  widthPt: 416,
  heightPt: 300,
  slices: [
    { label: "Private insurance", value: 62 },
    { label: "Medicare", value: 14 },
    { label: "Medicaid", value: 12 },
    { label: "Medicare Advantage", value: 8 },
    { label: "Uninsured", value: 4 },
  ],
  holePct: 50,
  order: "sheet-cw",
  rotation: 0,
  labelContent: "percent",
  categories: "outside",
  title: "N = 52",
  colors: ["#1E3A5F", "#2E6F9E", "#7CB4D8", "#CBD5E1", "#64748B", "#94A3B8"],
};

const INK = "#000000";
/** How far the pulled slice moves out, as a share of the radius (think-cell's c:explosion 10). */
const PULL = 0.1;
const GAP = 6;
const LEGEND_SQ = 8;

export type PlacedSlice = PieSlice & {
  color: string;
  /** Start and end angles in degrees clockwise from 12 o'clock. */
  from: number;
  to: number;
  share: number;
};

/** Slices in drawing order with their colours and angles; zero slices take no room. */
export function placeSlices(state: PieState): PlacedSlice[] {
  const coloured = state.slices.map((s, i) => ({
    ...s,
    value: Math.max(0, s.value),
    color: s.color || state.colors[i % Math.max(1, state.colors.length)] || "#64748B",
  }));
  const sorted =
    state.order === "asc-cw"
      ? [...coloured].sort((a, b) => a.value - b.value)
      : state.order === "desc-cw"
        ? [...coloured].sort((a, b) => b.value - a.value)
        : state.order === "sheet-ccw"
          ? [...coloured].reverse()
          : coloured;
  const total = sorted.reduce((t, s) => t + s.value, 0) || 1;
  let at = state.rotation;
  return sorted.map((s) => {
    const sweep = (s.value / total) * 360;
    const placed = { ...s, from: at, to: at + sweep, share: s.value / total };
    at += sweep;
    return placed;
  });
}

function valueText(state: PieState, s: PlacedSlice): string {
  const pct = `${Math.round(s.share * 100)}%`;
  const val = fmtVal(s.value, state.unitPrefix ?? "", state.unitSuffix ?? "", state.decimals);
  if (state.labelContent === "value") return val;
  if (state.labelContent === "both") return `${val} (${pct})`;
  return pct;
}

const polar = (c: Pt, r: number, deg: number): Pt => {
  const a = (deg * Math.PI) / 180;
  return { x: c.x + r * Math.sin(a), y: c.y - r * Math.cos(a) };
};

type Frame = {
  center: Pt;
  radius: number;
  size: number;
  /** Label column widths left and right of the pie. */
  sideW: [number, number];
  legend: { left: number; width: number };
};

const fontSize = (state: PieState) => fontSizeOf(state);

const midAngle = (s: PlacedSlice) => (s.from + s.to) / 2;
const onRight = (s: PlacedSlice) => ((midAngle(s) % 360) + 360) % 360 < 180;

function ringOf(state: PieState, radius: number) {
  const inner = (radius * state.holePct) / 100;
  return { inner, mid: state.holePct > 0 ? (radius + inner) / 2 : radius * 0.62 };
}

function insideFits(state: PieState, s: PlacedSlice, radius: number, size: number): boolean {
  const { inner, mid } = ringOf(state, radius);
  const ring = radius - inner;
  const sweep = ((s.to - s.from) * Math.PI) / 180;
  const w = textWidth(valueText(state, s), size) + 4;
  return (
    sweep * mid >= w &&
    w <= radius * 1.5 &&
    ring >= size * 1.4 &&
    boxInSlice(s, inner, radius, polar({ x: 0, y: 0 }, mid, midAngle(s)), w - 4, size)
  );
}

/** Whether a text box centred at `at` (relative to the centre) stays on the slice's fill. */
function boxInSlice(s: PlacedSlice, inner: number, radius: number, at: Pt, w: number, h: number) {
  const span = s.to - s.from;
  for (const [fx, fy] of [
    [-1, -1],
    [1, -1],
    [-1, 1],
    [1, 1],
  ] as const) {
    const x = at.x + (fx * w) / 2;
    const y = at.y + (fy * h) / 2;
    const d = Math.hypot(x, y);
    if (d > radius - 1 || d < inner + 1) return false;
    if (span >= 360) continue;
    const deg = ((((Math.atan2(x, -y) * 180) / Math.PI - s.from) % 360) + 360) % 360;
    if (deg > span) return false;
  }
  return true;
}

/** The text beside a slice: its category, with the value when the value does not fit inside. */
function outsideText(state: PieState, s: PlacedSlice, inside: boolean): string {
  const cat = state.categories === "outside" ? s.label : "";
  if (inside) return cat;
  return cat ? `${cat} ${valueText(state, s)}` : valueText(state, s);
}

function sideWidths(texts: string[], slices: PlacedSlice[], size: number, cap: number) {
  const w: [number, number] = [0, 0];
  texts.forEach((t, i) => {
    if (!t) return;
    const k = onRight(slices[i]!) ? 1 : 0;
    w[k] = Math.max(w[k], Math.min(cap, textWidth(t, size) + 4));
  });
  return w;
}

/** What goes beside a slice: with a legend only a value that does not fit inside. */
function besideText(state: PieState, s: PlacedSlice, inside: boolean): string {
  if (state.categories === "legend") return inside ? "" : valueText(state, s);
  return outsideText(state, s, inside);
}

function legendWidth(state: PieState, slices: PlacedSlice[], size: number): number {
  if (state.categories !== "legend") return 0;
  const longest = Math.max(...slices.map((s) => textWidth(s.label, size)));
  return Math.min(longest + LEGEND_SQ + 10, state.widthPt * 0.4);
}

/** Pie size and centre; labels beside the pie and the legend take only the room they need. */
export function pieFrame(state: PieState, slices = placeSlices(state)): Frame {
  const size = fontSize(state);
  const W = state.widthPt;
  const fullLegendW = legendWidth(state, slices, size);
  let inside = slices.map(() => true);
  let frame: Frame | undefined;
  for (let pass = 0; pass < 3; pass++) {
    const texts = slices.map((s, i) => besideText(state, s, inside[i]!));
    const sideW = sideWidths(texts, slices, size, W * 0.24);
    const pad = sideW.map((w) => (w > 0 ? w + GAP + 2 : 0)) as [number, number];
    const dMin = Math.min(state.heightPt - size * 2.4, W * 0.3);
    const spare = W - pad[0] - pad[1] - 20 - dMin;
    const floor = Math.min(fullLegendW, Math.max(LEGEND_SQ + 34, W * 0.2));
    const legendW = fullLegendW && Math.max(floor, Math.min(fullLegendW, spare));
    const legendPad = legendW > 0 ? legendW + 12 : 0;
    const room = W - pad[0] - pad[1] - legendPad - 8;
    const pull = slices.some((s) => s.label === state.pulled) ? 1 + PULL : 1;
    const d = Math.max(20, Math.min(state.heightPt - size * 2.4, room) / pull);
    const left = (room - d) / 2 + pad[0] + 4;
    frame = {
      center: { x: left + d / 2, y: state.heightPt / 2 },
      radius: d / 2,
      size,
      sideW,
      legend: { left: left + d + pad[1] + 12, width: legendW },
    };
    inside = slices.map((s) => insideFits(state, s, d / 2, size));
  }
  return frame!;
}

type Freeform = ReturnType<Slide["shapes"]["buildFreeform"]>;

/** Cubic Bézier nodes along a circle from `a0` to `a1` degrees, in steps of at most 90°. */
function arcNodes(fb: Freeform, c: Pt, r: number, a0: number, a1: number): void {
  const steps = Math.max(1, Math.ceil(Math.abs(a1 - a0) / 90));
  const sweep = (a1 - a0) / steps;
  const k = (4 / 3) * Math.tan((sweep * Math.PI) / 720) * r;
  for (let i = 0; i < steps; i++) {
    const [s, e] = [a0 + i * sweep, a0 + (i + 1) * sweep];
    const [p, q] = [polar(c, r, s), polar(c, r, e)];
    const [ts, te] = [(s * Math.PI) / 180, (e * Math.PI) / 180];
    const c1 = { x: p.x + k * Math.cos(ts), y: p.y + k * Math.sin(ts) };
    const c2 = { x: q.x - k * Math.cos(te), y: q.y - k * Math.sin(te) };
    fb.addNodes("Curve", "Corner", c1.x, c1.y, c2.x, c2.y, q.x, q.y);
  }
}

/** The pulled slice as a freeform wedge, since a chart point cannot move on its own. */
function drawWedge(slide: Slide, state: PieState, s: PlacedSlice, c: Pt, radius: number): void {
  const inner = (radius * state.holePct) / 100;
  const start = inner > 0 ? polar(c, inner, s.from) : c;
  const fb = slide.shapes.buildFreeform("Corner", start.x, start.y);
  const rim = polar(c, radius, s.from);
  fb.addNodes("Line", "Corner", rim.x, rim.y);
  arcNodes(fb, c, radius, s.from, s.to);
  if (inner > 0) {
    const back = polar(c, inner, s.to);
    fb.addNodes("Line", "Corner", back.x, back.y);
    arcNodes(fb, c, inner, s.to, s.from);
  } else fb.addNodes("Line", "Corner", c.x, c.y);
  const wedge = fb.convertToShape();
  wedge.fill.setSolidColor(s.color);
  wedge.lineFormat.color = "#FFFFFF";
  wedge.lineFormat.weight = 0.75;
}

/** The native chart; the pulled slice is left unfilled, as the API cannot explode one point. */
function drawPlot(
  slide: Slide,
  state: PieState,
  slices: PlacedSlice[],
  f: Frame,
  pulled: number,
): void {
  const d = f.radius * 2;
  const shape = slide.shapes.addChart({
    type: state.holePct > 0 ? "Doughnut" : "Pie",
    categories: slices.map((s) => s.label),
    series: [{ name: "Share", values: slices.map((s) => s.value) }],
    legendPosition: "none",
    left: f.center.x - f.radius - 4,
    top: f.center.y - f.radius - 4,
    width: d + 8,
    height: d + 8,
  });
  const chart = shape.getChart();
  chart.format.fill.clear();
  chart.format.border.clear();
  chart.plotArea.format.fill.clear();
  chart.plotArea.format.border.clear();
  chart.plotArea.set({ insideLeft: 0, insideTop: 0, insideWidth: d, insideHeight: d });
  const ser = chart.series.items[0]!;
  ser.firstSliceAngle = ((Math.round(state.rotation) % 360) + 360) % 360;
  if (state.holePct > 0) ser.doughnutHoleSize = Math.min(90, Math.max(10, state.holePct));
  ser.points.items.forEach((p, i) => {
    if (i === pulled) {
      p.format.fill.clear();
      p.format.border.clear();
      return;
    }
    p.format.fill.setSolidColor(slices[i]!.color);
    p.format.border.color = "#FFFFFF";
    p.format.border.weight = 0.75;
  });
}

type Outer = {
  text: string;
  anchor: Pt;
  y: number;
  h: number;
  right: boolean;
  out: number;
  size: number;
};

/** One size for the labels beside the pie, shrunk until neither side's stack overruns the frame. */
function fitOuter(outer: Outer[], f: Frame, H: number): void {
  const heights = (size: number, right: boolean) =>
    outer
      .filter((o) => o.right === right)
      .reduce(
        (acc, o) => acc + wrapLines(o.text, size, f.sideW[right ? 1 : 0] - 4) * size * 1.2 + 2,
        0,
      );
  let size = f.size;
  while (size > shrinkFloor(f.size, 0.6) && Math.max(heights(size, true), heights(size, false)) > H)
    size = Math.max(shrinkFloor(f.size, 0.6), size * 0.9);
  for (const o of outer) {
    o.size = size;
    o.h = wrapLines(o.text, size, f.sideW[o.right ? 1 : 0] - 4) * size * 1.2 + 2;
  }
}

/** Pushes one side's labels apart so none overlap, keeping them inside the frame where they can. */
function spread(labels: Outer[], H: number): void {
  labels.sort((a, b) => a.y - b.y);
  let floor = 0;
  for (const l of labels) {
    l.y = Math.max(l.y, floor + l.h / 2);
    floor = l.y + l.h / 2 + 1;
  }
  let ceil = H;
  for (const l of [...labels].reverse()) {
    l.y = Math.min(l.y, ceil - l.h / 2);
    ceil = l.y - l.h / 2 - 1;
  }
}

/** Where each leader meets its label: on the ring beside the pie, stepped out past other leaders. */
function leaderEnds(outer: Outer[], f: Frame): number[] {
  const xs = outer.map((o) => {
    const r = f.radius + GAP + o.out;
    const near = Math.min(
      Math.abs(o.y - o.h / 2 - f.center.y),
      Math.abs(o.y + o.h / 2 - f.center.y),
    );
    const dy = Math.abs(o.y - f.center.y) <= o.h / 2 ? 0 : near;
    const dx = Math.sqrt(Math.max(0, r * r - dy * dy));
    return f.center.x + (o.right ? dx : -dx);
  });
  // Labels far from the centre go first: their leaders pass the labels nearer the middle.
  const order = outer
    .map((_, i) => i)
    .sort((a, b) => {
      const da = Math.abs(outer[a]!.y - f.center.y);
      return Math.abs(outer[b]!.y - f.center.y) - da;
    });
  const done: number[] = [];
  for (const i of order) {
    const o = outer[i]!;
    const sign = o.right ? 1 : -1;
    for (const j of done) {
      const p = outer[j]!;
      if (p.right !== o.right) continue;
      const [lo, hi] = [Math.min(p.anchor.y, p.y), Math.max(p.anchor.y, p.y)];
      if (hi < o.y - o.h / 2 || lo > o.y + o.h / 2) continue;
      const reach = sign * Math.max(sign * p.anchor.x, sign * xs[j]!) + 3 * sign;
      if (sign * xs[i]! < sign * reach) xs[i] = reach;
    }
    done.push(i);
  }
  return xs;
}

function drawOutside(slide: Slide, state: PieState, outer: Outer[], f: Frame): void {
  fitOuter(outer, f, state.heightPt);
  spread(
    outer.filter((o) => o.right),
    state.heightPt,
  );
  spread(
    outer.filter((o) => !o.right),
    state.heightPt,
  );
  const xs = leaderEnds(outer, f);
  for (const [i, o] of outer.entries()) {
    const x = xs[i]!;
    if (Math.hypot(x - o.anchor.x, o.y - o.anchor.y) > GAP + 3) {
      addSegment(slide, o.anchor, { x, y: o.y });
    }
    const w = f.sideW[o.right ? 1 : 0];
    addLabel(
      slide,
      o.text,
      { left: o.right ? x + 2 : x - 2 - w, top: o.y - o.h / 2, width: w, height: o.h },
      { size: o.size, color: INK, align: o.right ? "Left" : "Right" },
    );
  }
}

function drawLegend(slide: Slide, slices: PlacedSlice[], f: Frame, H: number): void {
  const w = f.legend.width - LEGEND_SQ - 4;
  const heights = (size: number) =>
    slices.map((s) => wrapLines(s.label, size, w - 4) * size * 1.2 + size * 0.4);
  const word = Math.max(
    ...slices.flatMap((s) => s.label.split(/\s+/).map((x) => textWidth(x, f.size))),
  );
  let size = Math.max(shrinkFloor(f.size, 0.6), Math.min(f.size, (f.size * (w - 4)) / word));
  const total = (sz: number) => heights(sz).reduce((a, b) => a + b, 0);
  while (size > shrinkFloor(f.size, 0.6) && total(size) > H)
    size = Math.max(shrinkFloor(f.size, 0.6), size * 0.9);
  const hs = heights(size);
  let y = Math.max(0, f.center.y - total(size) / 2);
  slices.forEach((s, i) => {
    const lineH = hs[i]!;
    const sqTop = y + Math.min(lineH, size * 1.6) / 2 - LEGEND_SQ / 2;
    const sq = slide.shapes.addGeometricShape("Rectangle", {
      left: f.legend.left,
      top: sqTop,
      width: LEGEND_SQ,
      height: LEGEND_SQ,
    });
    sq.fill.setSolidColor(s.color);
    sq.lineFormat.visible = false;
    addLabel(
      slide,
      s.label,
      { left: f.legend.left + LEGEND_SQ + 4, top: y, width: w, height: lineH },
      { size, color: INK, align: "Left" },
    );
    y += lineH;
  });
}

function drawTitle(slide: Slide, state: PieState, f: Frame): void {
  if (!state.title || state.holePct === 0) return;
  const w = ((f.radius * state.holePct) / 100) * 1.4;
  const size = Math.min(f.size, (f.size * (w - 4)) / textWidth(state.title, f.size));
  if (size < Math.min(f.size, 6)) return;
  addLabel(
    slide,
    state.title,
    { left: f.center.x - w / 2, top: f.center.y - w / 2, width: w, height: w },
    { size, color: INK, bold: false },
  );
}

function drawInside(slide: Slide, s: PlacedSlice, text: string, at: Pt, size: number): void {
  const w = textWidth(text, size) + 8;
  addLabel(
    slide,
    text,
    { left: at.x - w / 2, top: at.y - size * 0.7, width: w, height: size * 1.4 },
    { size, color: isDark(s.color) ? "#FFFFFF" : INK, bold: false },
  );
}

export function renderPie(slide: Slide, state: PieState): void {
  const slices = placeSlices(state).filter((s) => s.value > 0);
  if (slices.length === 0) return;
  const f = pieFrame(state, slices);
  const pulled = slices.findIndex((s) => s.label === state.pulled);
  const shiftOf = (i: number) =>
    i === pulled ? polar({ x: 0, y: 0 }, f.radius * PULL, midAngle(slices[i]!)) : { x: 0, y: 0 };
  drawPlot(slide, state, slices, f, pulled);
  if (pulled >= 0) {
    const shift = shiftOf(pulled);
    const c = { x: f.center.x + shift.x, y: f.center.y + shift.y };
    drawWedge(slide, state, slices[pulled]!, c, f.radius);
  }
  const { mid } = ringOf(state, f.radius);
  const outer: Outer[] = [];
  for (const [i, s] of slices.entries()) {
    const angle = midAngle(s);
    const c = { x: f.center.x + shiftOf(i).x, y: f.center.y + shiftOf(i).y };
    const inside = insideFits(state, s, f.radius, f.size);
    if (inside) drawInside(slide, s, valueText(state, s), polar(c, mid, angle), f.size);
    const text =
      state.categories === "legend"
        ? inside
          ? ""
          : valueText(state, s)
        : outsideText(state, s, inside);
    if (!text) continue;
    const right = onRight(s);
    const w = f.sideW[right ? 1 : 0] || textWidth(text, f.size) + 4;
    const lines = wrapLines(text, f.size, w - 4);
    if (!f.sideW[right ? 1 : 0]) f.sideW[right ? 1 : 0] = w;
    const anchor = polar(c, f.radius, angle);
    const out = i === pulled ? f.radius * PULL : 0;
    const y = polar(f.center, f.radius + GAP + out, angle).y;
    outer.push({ text, anchor, y, h: lines * f.size * 1.2 + 2, right, out, size: f.size });
  }
  drawOutside(slide, state, outer, f);
  if (state.categories === "legend") drawLegend(slide, slices, f, state.heightPt);
  drawTitle(slide, state, f);
}

/** The pie's centre and, per slice, its two edges and the middle of its arc. */
export function piePoints(state: PieState): ConnectPoint[] {
  const slices = placeSlices(state).filter((s) => s.value > 0);
  if (slices.length === 0) return [];
  const f = pieFrame(state, slices);
  const points: ConnectPoint[] = [{ id: "centre", label: "Centre", ...f.center }];
  for (const s of slices) {
    const shift =
      s.label === state.pulled
        ? polar({ x: 0, y: 0 }, f.radius * PULL, midAngle(s))
        : { x: 0, y: 0 };
    const c = { x: f.center.x + shift.x, y: f.center.y + shift.y };
    const rim = (id: string, label: string, deg: number) => ({
      id: `${s.label}|${id}`,
      label: `${s.label} · ${label}`,
      ...polar(c, f.radius, deg),
    });
    points.push(
      rim("from", "start edge", s.from),
      rim("mid", "arc middle", midAngle(s)),
      rim("to", "end edge", s.to),
    );
  }
  return points;
}

export const pieComponent: PptxComponent<PieState> = {
  type: "reducto.pie",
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
      renderPie(slide, state);
    }),
};
