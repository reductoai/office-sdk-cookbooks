import { isDark } from "../chart/theme.ts";
import type { PptxComponent } from "@reductoai/pptx/components";
import {
  EPS,
  type Candidate,
  type Disc,
  type LabelSpec,
  type Mark,
  type Pt,
  type Reach,
  type Rect,
  type Scene,
  COLORS,
  LABEL_COST,
  OFFICE,
  PREFERRED,
  SPACE,
  STROKE,
  MAX_ROUNDS,
  around,
  bottom,
  centre,
  centred,
  dock,
  em,
  fitEntries,
  fitSpan,
  inset,
  labelMarks,
  labelShapes,
  legend,
  nearestIn,
  place,
  radians,
  reachAt,
  rectAt,
  rectInDisc,
  right,
  segmentMeetsRect,
  touching,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import type { Slide } from "../chart/native.ts";
import * as z from "zod";
import { chartFallback, type ConnectPoint, Datasheet, fmtVal, fontSizeOf } from "./shared.ts";

export const PieSlice = z.strictObject({
  label: z.string(),
  value: z.number().nonnegative(),
  color: z.string().optional(),
});
export type PieSlice = z.infer<typeof PieSlice>;

/** Slice order: sheet order either way round, or sorted clockwise. */
export const PieOrder = z.enum(["sheet-cw", "sheet-ccw", "asc-cw", "desc-cw"]);
export type PieOrder = z.infer<typeof PieOrder>;

export const PieState = z.strictObject({
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  widthPt: z.number(),
  heightPt: z.number(),
  slices: z.array(PieSlice),
  /** Hole diameter as a percent of the pie; 0 draws a pie, 10–90 a doughnut. */
  holePct: z.number(),
  order: PieOrder,
  /** Where the first slice starts, in degrees clockwise from 12 o'clock. */
  rotation: z.number(),
  labelContent: z.enum(["percent", "value", "both"]),
  /** Category names beside their slices, in a legend, or hidden. */
  categories: z.enum(["outside", "legend", "none"]),
  /** Text in the doughnut hole. */
  title: z.string().optional(),
  /** The label of the slice pulled out of the pie. */
  pulled: z.string().optional(),
  /** Slice colours in order, reused when there are more slices. */
  colors: z.array(z.string()),
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  decimals: z.number().optional(),
  /** The datasheet runs categories down column A (Transpose Rows and Columns). */
  transposed: z.boolean().optional(),
  datasheet: Datasheet.optional(),
});
export type PieState = z.infer<typeof PieState>;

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

export type PlacedSlice = PieSlice & {
  color: string;
  /** Start and end angles in radians clockwise from 12 o'clock. */
  from: number;
  to: number;
  share: number;
};

/** Slices in drawing order with their colours and angles; zero slices take no room. */
export function placeSlices(state: PieState): PlacedSlice[] {
  const coloured = state.slices.map((s, i) => ({
    ...s,
    value: Math.max(0, s.value),
    color: s.color || state.colors[i % Math.max(1, state.colors.length)] || COLORS.fallback,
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
  let at = radians(state.rotation);
  return sorted.map((s) => {
    const sweep = (s.value / total) * 2 * Math.PI;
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

/** The text beside a slice: its category, with the value when the value does not fit inside. */
function besideText(state: PieState, s: PlacedSlice, inside: boolean): string {
  const cat = state.categories === "outside" ? s.label : "";
  if (inside) return cat;
  return cat ? `${cat} ${valueText(state, s)}` : valueText(state, s);
}

const mid = (s: PlacedSlice) => (s.from + s.to) / 2;
/** The unit vector at an angle clockwise from 12 o'clock (y down). */
const dirOf = (a: number): Pt => ({ x: Math.sin(a), y: -Math.cos(a) });
const along = (c: Pt, d: Pt, r: number): Pt => ({ x: c.x + d.x * r, y: c.y + d.y * r });
const dist = (a: Pt, b: Pt) => Math.hypot(a.x - b.x, a.y - b.y);

/** Whether a box lies on a slice's fill, a pad clear of its rim, its hole and its edges. */
function onSlice(box: Rect, c: Pt, inner: number, r: number, s: PlacedSlice, pad: number): boolean {
  const corners = [box.left, right(box)].flatMap((x) => [box.top, bottom(box)].map((y) => ({ x, y })));
  if (corners.some((p) => dist(p, c) > r - pad) || dist(nearestIn(box, c), c) < inner + pad) return false;
  const span = s.to - s.from;
  if (span >= 2 * Math.PI - EPS) return true;
  const grown = inset(box, -pad);
  if ([s.from, s.to].some((a) => segmentMeetsRect([c, along(c, dirOf(a), r)], grown))) return false;
  const m = centre(box);
  const a = Math.atan2(m.x - c.x, c.y - m.y) - s.from;
  return ((a % (2 * Math.PI)) + 2 * Math.PI) % (2 * Math.PI) <= span;
}

/** Spots for a value on its slice: along the bisector from the rim inward, the rim first. */
function insideCandidates(text: string, s: PlacedSlice, c: Pt, inner: number, r: number, fs: number): Candidate[] {
  const d = dirOf(mid(s));
  const pad = em(fs, SPACE.pad);
  const step = em(fs, SPACE.gap);
  const color = isDark(s.color) ? COLORS.onDark : COLORS.ink;
  return labelShapes(text, { size: fs }).flatMap((m) => {
    const out: Candidate[] = [];
    const rim = r - pad - (m.width / 2) * Math.abs(d.x) - (m.height / 2) * Math.abs(d.y);
    for (let rho = rim; rho >= inner; rho -= step) {
      const cand = centred(along(c, d, rho), m, rim - rho + em(fs, LABEL_COST.shape * m.rank));
      if (onSlice(cand.box, c, inner, r, s, pad)) out.push({ ...cand, color });
    }
    return out;
  });
}

export type PieFrame = {
  slices: PlacedSlice[];
  center: Pt;
  radius: number;
  /** Per slice, whether its value goes on the slice. */
  inside: boolean[];
  /** The pulled slice's index, or -1. */
  pulled: number;
  /** The legend's band right of the pie, when there is one. */
  legendSlot?: Rect;
  /** The smallest radius the pie gives its labels room down to. */
  floor: number;
};

const legendItems = (state: PieState, slices: PlacedSlice[]) =>
  state.categories === "legend"
    ? slices.map((s) => ({ text: s.label, color: s.color, swatch: "square" as const }))
    : [];
const legendOf = (state: PieState, slices: PlacedSlice[]) =>
  legend(legendItems(state, slices), fontSizeOf(state), (state.widthPt * (1 - SPACE.plotShare)) / 2);

/**
 * The largest pie whose disc, pulled slice and labels off the rim fit beside the legend. A value that does not fit
 * on its slice joins the label outside, which shrinks the pie, so values only ever move out and the solve ends.
 */
export function pieFrame(state: PieState, cap = Infinity): PieFrame {
  const slices = placeSlices(state).filter((s) => s.value > 0);
  const fs = fontSizeOf(state);
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const leg = legendOf(state, slices);
  const docked = dock(
    rectAt(0, 0, state.widthPt, state.heightPt),
    [{ side: "right", size: () => (leg.width ? leg.width + gap : 0) }],
    gap,
  );
  const plot = docked.plot;
  const pulled = slices.findIndex((s) => s.label === state.pulled);
  const pullOf = (i: number) => (i === pulled ? OFFICE.pieExplosion : 0);
  const floor = (SPACE.plotShare * Math.min(plot.width, plot.height)) / 2;
  let inside = slices.map(() => true);
  for (;;) {
    const shapes = slices.map((s, i) => {
      const t = besideText(state, s, inside[i]!);
      return t ? labelShapes(t, { size: fs }) : [];
    });
    // What reaches out on each side, as a * radius + b from the centre, with the labels' boxes as they touch a pie
    // of radius r (a label's box moves out at least as fast as its slice's rim, so the line is safe below r).
    const reachesAt = (step: number, r: number) => {
      const sides: Record<"left" | "right" | "top" | "bottom", Reach[]> = { left: [], right: [], top: [], bottom: [] };
      slices.forEach((s, i) => {
        const d = dirOf(mid(s));
        const k = 1 + pullOf(i);
        sides.left.push({ a: 1 - d.x * pullOf(i), b: 0 });
        sides.right.push({ a: 1 + d.x * pullOf(i), b: 0 });
        sides.top.push({ a: 1 - d.y * pullOf(i), b: 0 });
        sides.bottom.push({ a: 1 + d.y * pullOf(i), b: 0 });
        const m = shapes[i]![Math.min(step, shapes[i]!.length - 1)];
        if (!m) return;
        const o = touching({ x: d.x * r * pullOf(i), y: d.y * r * pullOf(i), r }, d, m.width, m.height, pad);
        sides.left.push({ a: -d.x * k, b: -o.left + d.x * k * r });
        sides.right.push({ a: d.x * k, b: right(o) - d.x * k * r });
        sides.top.push({ a: -d.y * k, b: -o.top + d.y * k * r });
        sides.bottom.push({ a: d.y * k, b: bottom(o) - d.y * k * r });
      });
      return sides;
    };
    const steps = Math.max(1, ...shapes.map((s) => s.length));
    let sides = reachesAt(0, 0);
    let radius = 0;
    for (let step = 0; step < steps && radius < floor; step++) {
      // From the largest pie down: refit with the boxes at the last radius until it settles.
      radius = Math.min(Math.min(plot.width, plot.height) / 2, Math.max(cap, floor));
      for (let round = 0; round < MAX_ROUNDS; round++) {
        sides = reachesAt(step, radius);
        const next = Math.min(fitSpan(sides.left, sides.right, plot.width), fitSpan(sides.top, sides.bottom, plot.height));
        if (next >= radius - EPS) break;
        radius = next;
      }
    }
    radius = Math.max(radius, floor);
    const centreOn = (lo: number, room: number, back: Reach[], fwd: Reach[]) => {
      const [b, f] = [reachAt(back, radius), reachAt(fwd, radius)];
      return lo + (b + f <= room ? (room - b - f) / 2 + b : room / 2);
    };
    const center = {
      x: centreOn(plot.left, plot.width, sides.left, sides.right),
      y: centreOn(plot.top, plot.height, sides.top, sides.bottom),
    };
    const inner = (radius * state.holePct) / 100;
    const next = slices.map(
      (s, i) =>
        inside[i]! &&
        insideCandidates(valueText(state, s), s, along(center, dirOf(mid(s)), radius * pullOf(i)), inner, radius, fs)
          .length > 0,
    );
    if (next.every((v, i) => v === inside[i]))
      return { slices, center, radius, inside, pulled, floor, legendSlot: leg.width ? docked.slots[0] : undefined };
    inside = next;
  }
}

const PIE = "pie";

/** Directions for a label off a slice: its bisector, then the compass directions within a right angle of it, nearest first. */
function dirsFor(a: number): Pt[] {
  const d = dirOf(a);
  const dot = (p: Pt) => p.x * d.x + p.y * d.y;
  return [d, ...PREFERRED.filter((p) => dot(p) > EPS).sort((p, q) => dot(q) - dot(p))];
}

/** A pie's frame and scene: the pie gives up radius, down to its floor, before it drops a label. */
function solvePie(state: PieState): { f: PieFrame; scene: Scene } {
  const step = em(fontSizeOf(state), SPACE.gap);
  let f = pieFrame(state);
  let scene = drawPie(state, f);
  while (scene.dropped.length && f.radius - step >= f.floor) {
    f = pieFrame(state, f.radius - step);
    scene = drawPie(state, f);
  }
  return { f, scene };
}

/** A pie or doughnut as a scene: the native pie, values on their slices, names off the rim, the legend. */
export const pieScene = (state: PieState): Scene => solvePie(state).scene;

function drawPie(state: PieState, f: PieFrame): Scene {
  const W = state.widthPt;
  const H = state.heightPt;
  const scene: Scene = { width: W, height: H, marks: [], dropped: [] };
  if (!f.slices.length) return scene;
  const fs = fontSizeOf(state);
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const frame = rectAt(0, 0, W, H);
  const { slices, center, radius, pulled } = f;
  const pull = OFFICE.pieExplosion;
  const centreOf = (i: number) => along(center, dirOf(mid(slices[i]!)), i === pulled ? radius * pull : 0);
  const marks = scene.marks;
  // An empty frame keeps the group as large as the chart's box.
  marks.push({ kind: "rect", role: "frame", rect: frame, obstacle: "none" });

  const side = 2 * radius * (pulled >= 0 ? 1 + pull : 1);
  const discs: Disc[] = [{ ...center, r: radius }, ...(pulled >= 0 ? [{ ...centreOf(pulled), r: radius }] : [])];
  marks.push({
    kind: "native",
    role: "pie",
    plot: rectAt(center.x - side / 2, center.y - side / 2, side, side),
    chart: {
      type: "pie",
      slices: slices.map(({ label, value, color }) => ({ label, value, color })),
      hole: state.holePct,
      firstAngle: state.rotation,
      pulled: pulled >= 0 ? { index: pulled, percent: pull * 100 } : undefined,
    },
    drawn: discs.map((disc): Mark => ({ kind: "disc", role: "pie", key: PIE, disc, fill: slices[0]!.color })),
  });

  if (f.legendSlot) {
    const leg = legendOf(state, slices);
    const top = Math.max(0, Math.min(H - leg.height, center.y - leg.height / 2));
    const entries = fitEntries(leg.marks({ x: f.legendSlot.left + gap, y: top }), frame, "no room in the legend");
    marks.push(...entries.marks);
    scene.dropped.push(...entries.dropped);
  }

  const inner = (radius * state.holePct) / 100;
  const specs: LabelSpec[] = slices.flatMap((s, i) => {
    const out: LabelSpec[] = [];
    const c = centreOf(i);
    const value = valueText(state, s);
    if (f.inside[i])
      out.push({ id: `value:${i}`, text: value, role: "value", key: PIE, color: COLORS.ink, candidates: insideCandidates(value, s, c, inner, radius, fs) });
    const text = besideText(state, s, f.inside[i]!);
    // The leader starts where its stroke sits on the rim.
    const rim = along(c, dirOf(mid(s)), radius + STROKE.leader / 2);
    if (text)
      out.push({
        id: `name:${i}`,
        text,
        role: "name",
        key: `slice:${i}`,
        color: COLORS.ink,
        candidates: around({ ...c, r: radius }, labelShapes(text, { size: fs }), frame, fs, dirsFor(mid(s)), rim),
      });
    return out;
  });
  if (state.title && inner > 0) {
    const hole = { ...center, r: inner - pad };
    specs.push({
      id: "title",
      text: state.title,
      role: "title",
      key: PIE,
      color: COLORS.ink,
      priority: 1,
      candidates: labelShapes(state.title, { size: fs })
        .filter((m) => m.lines.length === 1)
        .map((m) => centred(center, m, em(fs, LABEL_COST.shape * m.rank)))
        .filter((c) => rectInDisc(c.box, hole)),
      home: rectAt(center.x - inner, center.y - inner, 2 * inner, 2 * inner),
    });
  }
  const placed = place(specs, marks, frame, fs);
  marks.push(...labelMarks(placed));
  scene.dropped.push(...placed.dropped);
  return scene;
}

export function renderPie(slide: Slide, state: PieState): void {
  emit(pieScene(state), slide);
}

/** The pie's centre and, per slice, its two edges and the middle of its arc. */
export function piePoints(state: PieState): ConnectPoint[] {
  const { slices, center, radius, pulled } = solvePie(state).f;
  if (!slices.length) return [];
  const points: ConnectPoint[] = [{ id: "centre", label: "Centre", ...center }];
  slices.forEach((s, i) => {
    const c = along(center, dirOf(mid(s)), i === pulled ? radius * OFFICE.pieExplosion : 0);
    const rim = (id: string, label: string, a: number) => ({
      id: `${s.label}|${id}`,
      label: `${s.label} · ${label}`,
      ...along(c, dirOf(a), radius),
    });
    points.push(rim("from", "start edge", s.from), rim("mid", "arc middle", mid(s)), rim("to", "end edge", s.to));
  });
  return points;
}

export const pieComponent: PptxComponent<PieState> = {
  type: "reducto.pie",
  fallback: (state) => chartFallback(state, (slide) => renderPie(slide, state)),
};
