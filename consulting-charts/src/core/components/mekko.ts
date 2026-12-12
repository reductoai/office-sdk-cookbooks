import { isDark } from "../chart/theme.ts";
import type { PptxComponent } from "@reductoai/pptx/components";
import {
  type LabelSpec,
  type Mark,
  type Rect,
  type Scene,
  COLORS,
  EPS,
  SPACE,
  STROKE,
  axis, breakUnder,
  categoryAxis,
  bottom,
  centre,
  centred,
  dock,
  em,
  inOrBeside,
  inset,
  labelMarks,
  labelShapes,
  line,
  lineHeight,
  linear,
  fitTicks,
  place,
  rectAt,
  right,
  scale,
  sliding,
  type Guide,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import type { Slide } from "../chart/native.ts";
import * as z from "zod";
import { chartFallback, type ConnectPoint, Datasheet, NamedSeries, dataDecimals, fmtVal, fontSizeOf } from "./shared.ts";

export const MekkoColumn = z.strictObject({
  label: z.string().regex(/\S/),
  /** One value per series, in the data's own units: on the percent axis a column is as wide as their total. */
  values: z.array(z.number().nonnegative()),
  /** Column width on a unit axis (`axis: "unit"`), the column total when unset. The percent axis ignores it. */
  width: z.number().optional(),
  /** The category's 100%= value: % cells stand for that share of it. */
  hundred: z.number().optional(),
});
export type MekkoColumn = z.infer<typeof MekkoColumn>;

export const MekkoOther = z.strictObject({
  /** Series moved into Other (Move to Other Series). */
  series: z.array(z.string()).optional(),
  /** Segments under this % of their column join too. */
  cutoff: z.number().min(0).max(100).optional(),
  /** 0-based columns that have an Other segment; all by default. */
  columns: z.array(z.number()).optional(),
  name: z.string().optional(),
  /** A solid fill instead of the black-on-white hatch. */
  color: z.string().optional(),
});
export type MekkoOther = z.infer<typeof MekkoOther>;

export const MekkoState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  /** Label decimals; by default as many as the most precise cell. */
  decimals: z.number().optional(),
  series: z.array(NamedSeries),
  columns: z.array(MekkoColumn),
  bracket: z
    .strictObject({ from: z.number(), to: z.number(), label: z.string().optional() })
    .nullable()
    .optional(),
  /** Show the value axis and name series right of the last column; by default it is hidden and series are named left of the first. */
  /** Trace the exposed edge of the columns. */
  ridge: z.boolean().optional(),
  axisMax: z.number().positive().optional(),
  gridlines: z.boolean().optional(),
  /** Mean column height on a unit axis, optionally weighted by column width. */
  average: z.enum(["mean","weighted"]).optional(),
  percentAxis: z.boolean().optional(),
  /** "unit": columns are as tall as their totals on one scale and segments show values (Mekko with unit axis). */
  axis: z.enum(["percent", "unit"]).optional(),
  /** Other Series: chosen segments merge into one hatched segment on top of their column. */
  other: MekkoOther.nullable().optional(),
  /** The datasheet has a 100%= row under the categories. */
  baseRow: z.boolean().optional(),
  /** The datasheet has a Width (X extent) row under the categories. */
  widthRow: z.boolean().optional(),
  /** The datasheet runs categories down column A (Transpose Rows and Columns). */
  transposed: z.boolean().optional(),
  datasheet: Datasheet.optional(),
});
export type MekkoState = z.infer<typeof MekkoState>;

type Seg = { name: string; color: string; val: number; other?: boolean };

/** The Other segment's colour where a hatch cannot be drawn. */
const OTHER_GREY = "#D9D9D9";

/** The sheet's first series stacks on top, so the bottom segment is the last series. */
const stackOrder = (state: MekkoState) => state.series.map((ser, si) => [ser, si] as const).reverse();

/** Whether a series' segment in a column goes into Other. */
function inOther(other: MekkoOther | null | undefined, ci: number, name: string, share: number) {
  if (!other || (other.columns && !other.columns.includes(ci))) return false;
  return Boolean(other.series?.includes(name)) || share < Math.max(0, other.cutoff ?? 0) / 100;
}

/** A column's segments bottom-up, small ones folded into the Other segment on top. */
export function columnSegments(state: MekkoState, ci: number): Seg[] {
  const col = state.columns[ci];
  if (!col) return [];
  const total = col.values.reduce((a, b) => a + Math.max(0, b), 0) || 1;
  let rest = 0;
  const segs: Seg[] = [];
  for (const [ser, si] of stackOrder(state)) {
    const val = Math.max(0, col.values[si] ?? 0);
    if (val <= 0) continue;
    if (inOther(state.other, ci, ser.name, val / total)) rest += val;
    else segs.push({ name: ser.name, color: ser.color, val });
  }
  if (rest > 0)
    segs.push({ name: state.other?.name ?? "Other", color: state.other?.color ?? OTHER_GREY, val: rest, other: true });
  return segs;
}

export const DEFAULT_MEKKO: MekkoState = {
  widthPt: 864,
  heightPt: 392,
  unitPrefix: "$",
  unitSuffix: "B",
  series: [
    { name: "Enterprise", color: "#1E3A5F" },
    { name: "Mid-Market", color: "#2E6F9E" },
    { name: "SMB", color: "#7CB4D8" },
    { name: "Self-Serve", color: "#CBD5E1" },
  ],
  columns: [
    { label: "North America", values: [26, 14, 8, 4] },
    { label: "EMEA", values: [13, 10, 6, 3] },
    { label: "APAC", values: [6, 7, 6, 5] },
    { label: "LATAM", values: [2, 3, 4, 3] },
  ],
  bracket: { from: 0, to: 1 },
};

const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);

/** Geometry shared by the scene and the connector points: the plot, each column's band and segment rects. */
function layout(state: MekkoState) {
  const W = state.widthPt;
  const H = state.heightPt;
  const fs = fontSizeOf(state);
  const frame = rectAt(0, 0, W, H);
  const pad = em(fs, SPACE.pad);
  const unit = state.axis === "unit";
  const decimals = state.decimals ?? dataDecimals(state.columns.flatMap((c) => c.values));
  const fmt = (v: number) => fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", decimals);
  const cols = state.columns.map((c, ci) => {
    const segs = columnSegments(state, ci);
    return { label: c.label, segs, total: sum(segs.map((s) => s.val)) };
  });
  const basis = cols.map((c, ci) => (unit ? Math.max(0, state.columns[ci]!.width ?? c.total) : c.total));
  const basisSum = sum(basis) || 1;
  const top = unit ? Math.max(EPS, state.axisMax ?? 0, ...cols.map((c) => c.total)) : 100;
  const valueScale = (plot: Rect) => {
    const d = fitTicks((k) => linear(0, top, k, { min: 0, max: top }), plot.height, () => lineHeight(fs), em(fs, SPACE.tickSpace));
    return scale(d, bottom(plot), plot.top);
  };
  const bands = (plot: Rect): [number, number][] => {
    let at = 0;
    return basis.map((b) => {
      const a = at;
      at += b;
      return [plot.left + (plot.width * a) / basisSum, plot.left + (plot.width * at) / basisSum];
    });
  };

  const names = state.percentAxis ? "right" : "left";
  const nameList = [...state.series.map((s) => s.name), ...(cols.some((c) => c.segs.some((s) => s.other)) ? [state.other?.name ?? "Other"] : [])];
  const gutter = Math.min(
    (W * (1 - SPACE.plotShare)) / 2,
    Math.max(0, ...nameList.map((n) => labelShapes(n, { size: fs })[0]?.width ?? 0)),
  );
  const guides: Guide[] = [{ side: names, size: () => gutter + pad }];
  const valueAxis = state.percentAxis
    ? axis({ side: "left", scaleFor: valueScale, format: (v) => (unit ? fmt(v) : `${v}%`), fontSize: fs })
    : null;
  if (valueAxis) guides.push(valueAxis.guide);
  const categories = categoryAxis({ side: "bottom", texts: cols.map((c) => c.label), slots: bands, fontSize: fs, role: "category" });
  const ends = (plot: Rect) => cols.map((c) => (unit ? valueScale(plot).map(c.total) : plot.top));
  const totals = categoryAxis({ side: "top", texts: cols.map((c) => fmt(c.total)), slots: bands, ends, fontSize: fs, role: "total" });
  guides.push(categories.guide, totals.guide);
  const br = state.bracket;
  const span: [number, number] | null =
    br && cols[Math.min(br.from, br.to)] && cols[Math.max(br.from, br.to)] ? [Math.min(br.from, br.to), Math.max(br.from, br.to)] : null;
  if (span) guides.push({ side: "top", layer: 1, size: () => lineHeight(fs) + pad + SPACE.tick });
  const { plot, slots } = dock(frame, guides, pad);

  const y = valueScale(plot);
  const xs = bands(plot);
  const columns = cols.map((c, ci) => {
    const [x0, x1] = xs[ci]!;
    const h = (v: number) => (unit ? bottom(plot) - y.map(v) : (plot.height * v) / (c.total || 1));
    let at = bottom(plot);
    const rects = c.segs.map((s) => {
      const r = rectAt(x0, at - h(s.val), x1 - x0, h(s.val));
      at = r.top;
      return r;
    });
    return { ...c, x0, x1, rects };
  });
  return { y, basis, W, H, fs, frame, pad, unit, fmt, plot, columns, names, gutter, valueAxis, categories, totals, span, bracketSlot: slots.at(-1)! };
}

/** The Mekko as marks: segments, the value axis, the bracket and every label placed in one call. */
export function mekkoScene(state: MekkoState): Scene {
  const L = layout(state);
  const { fs, frame, pad, plot, columns } = L;
  const marks: Mark[] = [];
  const specs: LabelSpec[] = [];
  const style = { size: fs };
  const separator = { color: COLORS.onDark, weight: STROKE.axis };

  columns.forEach((c, ci) =>
    c.segs.forEach((s, k) => {
      const rect = c.rects[k]!;
      const key = `seg:${ci}:${k}`;
      const hatch = s.other && !state.other?.color;
      marks.push({ kind: "rect", role: "segment", key, rect, fill: s.color, stroke: separator, hatch: hatch ? COLORS.ink : undefined });
      const text = L.unit ? L.fmt(s.val) : `${Math.round((s.val / (c.total || 1)) * 100)}%`;
      const shapes = labelShapes(text, style);
      specs.push({
        id: `value:${key}`,
        text,
        key,
        role: "value",
        color: COLORS.ink,
        candidates: inOrBeside(rect, shapes, fs, [], !hatch && isDark(s.color) ? COLORS.onDark : COLORS.ink),
        home: centred(centre(rect), shapes[0]!).box,
      });
    }),
  );
  if (state.ridge) {
    const ridge = columns.flatMap((c) => {
      const y = c.rects.at(-1)?.top ?? bottom(plot);
      return [
        { x: c.x0, y },
        { x: c.x1, y },
      ];
    });
    marks.push({ kind: "path", role: "ridge", points: ridge, stroke: { color: COLORS.ink, weight: STROKE.axis * 2 } });
  }
  if (state.gridlines)
    for (const v of L.y.ticks) {
      const y = L.y.map(v);
      marks.push({
        ...line({ x: plot.left, y }, { x: right(plot), y }, "grid", { color: COLORS.hairline, weight: STROKE.grid }),
        obstacle: "none",
      });
    }
  if (state.average && L.unit) {
    const weights = L.basis.map((w) => (state.average === "weighted" ? w : 1));
    if (sum(weights) > 0) {
      const y = L.y.map(sum(columns.map((c, i) => c.total * weights[i]!)) / sum(weights));
      marks.push({
        ...line({ x: plot.left, y }, { x: right(plot), y }, "average", {
          color: COLORS.ink,
          weight: STROKE.axis,
          dash: "dash",
        }),
        breaks: true,
      });
    }
  }
  if (L.valueAxis) marks.push(...L.valueAxis.marks(plot));

  // Series names beside the first column (the last with the axis shown), each sliding along it to stay clear.
  const edge = L.names === "left" ? columns[0] : columns.at(-1);
  if (edge) {
    const anchorOf = (name: string): Rect | undefined => {
      const k = edge.segs.findIndex((s) => s.name === name);
      if (k >= 0) return edge.rects[k];
      const other = edge.segs.findIndex((s) => s.other);
      return state.series.some((s) => s.name === name) && other >= 0 ? edge.rects[other] : undefined;
    };
    const nameList = [...state.series.map((s) => s.name), ...(edge.segs.some((s) => s.other) ? [state.other?.name ?? "Other"] : [])];
    for (const name of new Set(nameList)) {
      const r = anchorOf(name);
      if (!r) continue;
      const k = edge.rects.indexOf(r);
      const shapes = labelShapes(name, style).filter((m) => m.width <= L.gutter);
      const step = pad;
      const candidates = shapes.flatMap((m) => {
        const x = L.names === "left" ? plot.left - pad - m.width : right(plot) + pad;
        const home = { box: rectAt(x, centre(r).y - m.height / 2, m.width, m.height), text: m, align: L.names === "left" ? ("right" as const) : ("left" as const), cost: em(fs, m.rank) };
        return [...sliding(home, 0, frame.top - home.box.top, step), ...sliding(home, 0, bottom(frame) - bottom(home.box), step)].map((c) => {
          const cy = centre(c.box).y;
          if (cy >= r.top && cy <= bottom(r)) return c;
          const bx = L.names === "left" ? right(c.box) : c.box.left;
          const ex = L.names === "left" ? plot.left : right(plot);
          return { ...c, leader: [{ x: bx, y: cy }, { x: ex, y: Math.min(bottom(r), Math.max(r.top, cy)) }] as [{ x: number; y: number }, { x: number; y: number }] };
        });
      });
      const m = labelShapes(name, style)[0]!;
      const home = rectAt(L.names === "left" ? plot.left - pad - m.width : right(plot) + pad, centre(r).y - m.height / 2, m.width, m.height);
      specs.push({ id: `name:${name}`, text: name, key: `seg:${columns.indexOf(edge)}:${k}`, role: "series", color: COLORS.ink, priority: 1, candidates, home });
    }
  }

  specs.push(...L.categories.specs(plot), ...L.totals.specs(plot));

  if (L.span) {
    const [a, b] = L.span;
    const x0 = columns[a]!.x0;
    const x1 = columns[b]!.x1;
    const yb = bottom(L.bracketSlot) - SPACE.tick;
    const ink = (a: number, b: number, c: number, d: number): Mark => ({ ...line({ x: a, y: b }, { x: c, y: d }, "bracket"), obstacle: "hard" });
    marks.push(ink(x0, yb, x1, yb), ink(x0, yb, x0, yb + SPACE.tick), ink(x1, yb, x1, yb + SPACE.tick));
    const spanSum = sum(columns.slice(a, b + 1).map((c) => c.total));
    const grand = sum(columns.map((c) => c.total)) || 1;
    const text = state.bracket?.label?.trim() || `${L.fmt(spanSum)} (${Math.round((spanSum / grand) * 100)}% of total)`;
    const candidates = labelShapes(text, style).map((m) => {
      const left = Math.max(frame.left, Math.min(right(frame) - m.width, (x0 + x1) / 2 - m.width / 2));
      return { box: rectAt(left, yb - pad - m.height, m.width, m.height), text: m, align: "center" as const, cost: em(fs, m.rank) };
    });
    specs.push({ id: "bracket", text, role: "bracket", color: COLORS.ink, priority: 1, candidates });
  }

  const placement = place(specs, marks, inset(frame, 0), fs);
  marks.push(...labelMarks(placement));
  return { width: L.W, height: L.H, marks: state.average ? breakUnder(marks, placement) : marks, dropped: placement.dropped };
}

/** Where a universal connector can attach: each segment's top corners and each column's base corners. */
export function mekkoPoints(state: MekkoState): ConnectPoint[] {
  const { plot, columns } = layout(state);
  return columns.flatMap((c) => {
    const pair = (id: string, label: string, y: number): ConnectPoint[] => [
      { id: `${c.label}|${id}|a`, label: `${c.label} · ${label} left`, x: c.x0, y },
      { id: `${c.label}|${id}|b`, label: `${c.label} · ${label} right`, x: c.x1, y },
    ];
    return [...pair("", "base", bottom(plot)), ...c.segs.flatMap((s, k) => pair(s.name, s.name, c.rects[k]!.top))];
  });
}

export function renderMekko(slide: Slide, state: MekkoState): void {
  emit(mekkoScene(state), slide);
}

export const mekkoComponent: PptxComponent<MekkoState> = {
  type: "reducto.mekko",
  fallback: (state) => chartFallback(state, (slide) => renderMekko(slide, state)),
};
