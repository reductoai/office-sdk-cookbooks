import { applyOverlays, overlayGuides, type Overlay } from "../chart/overlay.ts";
import { isDark } from "../chart/theme.ts";
import type { PptxComponent } from "@reductoai/pptx/components";
import {
  type Candidate, type Domain, type Dropped, type Guide, type LabelSpec, type Mark, type Placed,
  type Rect, type Reach, type Scene, COLORS, EPS, LABEL_COST, MAX_ROUNDS, SPACE, STROKE, around, band, beside, bottom, centre, centred, broken, dock, em,
  categoryAxis, fitEntries, inset, segmentMeetsRect, fitSpan, reachAt, breakUnder, labelMarks, labelShapes, legend, line, lineWidth, measure, place, rectAt, right,
  scale, linear,
} from "../chart/index.ts";
import * as z from "zod";
import { ValueBreak, ValueLine } from "./column-state.ts";
import { type Pill, arrowMark as arrow, categoryBreakMarks, cutMarks, pillOf, withPills, pillSpec } from "./column/decor.ts";
import { type Arrow, type Dir, type End, type Top, arrowMarks as overMarks, arrowReaches, makeArrow } from "./column/arrows.ts";
import { emit } from "../chart/emit.ts";
import { LabelOverride, findOverride, withOverride } from "./labels.ts";
import type { NativeSeries, Slide } from "../chart/native.ts";
import { type ConnectPoint, Datasheet, NamedSeries, cagrOf, cagrText, chartFallback, dataDecimals, fmtSignedPct, fmtVal, fontSizeOf } from "./shared.ts";

const WaterfallStep = z.strictObject({
  label: z.string().regex(/\S/),
  kind: z.literal("step"),
  values: z.array(z.number()),
  restart: z.boolean().optional(),
  /** A connector reattached at the column's other end: it runs against its values' sign. */
  reversed: z.boolean().optional(),
  hundred: z.number().optional(),
});
const WaterfallTotal = z.strictObject({
  label: z.string().regex(/\S/),
  kind: z.literal("total"),
  hundred: z.number().optional(),
});
/** `restart`: a deleted connector; the column starts a new summation from 0. */
export const WaterfallColumn = z.discriminatedUnion("kind", [WaterfallStep, WaterfallTotal]);
export type WaterfallColumn = z.infer<typeof WaterfallColumn>;

export const DiffArrow = z.strictObject({
  from: z.string(),
  to: z.string(),
  mode: z.enum(["percent", "delta"]),
  /** "level" (default) brackets the two levels; "total" bridges over the columns between them. */
  kind: z.enum(["level", "total"]).optional(),
  /** A reattached arrow end: a column's top or bottom instead of the level it ends at. */
  fromEnd: z.enum(["top", "bottom"]).optional(),
  toEnd: z.enum(["top", "bottom"]).optional(),
});
export type DiffArrow = z.infer<typeof DiffArrow>;

/** A CAGR arrow: the compound growth from one column's value to another's. */
export const WaterfallCagr = z.strictObject({
  from: z.string(),
  to: z.string(),
  caption: z.string().optional(),
  /**
   * The time from `from` to `to` in years, for a rate per year whatever the category labels. By default the rate
   * is per year when both labels are periods (2024, FY24, 2030E, Q1-24, 1Q24, H1 2024, Jan-24, 2024-01; Q3 or Mar
   * without a year count one period per category), and otherwise per category step, captioned "per period", not "p.a.".
   */
  years: z.number().positive().optional(),
});
export type WaterfallCagr = z.infer<typeof WaterfallCagr>;

export const WaterfallState = z.strictObject({
  orientation: z.enum(["column","bar"]).optional(),
  /** Place the first horizontal bar at the bottom, preserving the running total order. */
  reverseRows: z.boolean().optional(),
  /** Per-label edits; a column's own value label has no series. */
  labels: z.array(LabelOverride).optional(),
  /** A value line: a dashed rule across the plot at a value. */
  valueLine: ValueLine.nullable().optional(),
  widthPt: z.number(),
  heightPt: z.number(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  /** Decimals of every label; by default those of the most precise value. */
  decimals: z.number().optional(),
  series: z.array(NamedSeries),
  totalColor: z.string(),
  /**
   * Rise and fall colours, e.g. `{ increase: "#16A34A", decrease: "#DC2626" }`: every floating step piece is filled by
   * the sign of its value, `increase` above zero and `decrease` below, in place of its series colour. A step that
   * stacks several series colours each piece by its own value's sign (a column of +5 and -2 shows one piece of each);
   * a reversed column keeps its values' signs. Columns standing on the baseline (totals, and a first step from zero)
   * keep their own colours. The legend shows Increase and Decrease in place of the series no column shows. Default:
   * none, every piece in its series colour.
   */
  stepColors: z.strictObject({ increase: z.string(), decrease: z.string() }).optional(),
  columns: z.array(WaterfallColumn),
  arrows: z.array(DiffArrow),
  cagrArrows: z.array(WaterfallCagr).optional(),
  /** Value axis break: the range from..to is cut out of every column that spans it. */
  valueBreak: ValueBreak.nullable().optional(),
  /** Category axis breaks: a `//` mark on the baseline just before each named column. */
  categoryBreaks: z.array(z.string()).optional(),
  /** Label every floating column's net change above it (an opt-in total label). */
  stepTotals: z.boolean().optional(),
  /** The category label row: below the columns, or dragged above the plot. */
  categoryAxis: z.enum(["bottom", "top"]).optional(),
  /** Series labels: each series' name left of the first column it appears in. */
  seriesLabels: z.boolean().optional(),
  /** Show the series legend; by default only when there is more than one series. */
  showLegend: z.boolean().optional(),
  /** The datasheet has a 100%= row under the categories. */
  baseRow: z.boolean().optional(),
  /** The datasheet runs categories down column A (Transpose Rows and Columns). */
  transposed: z.boolean().optional(),
  datasheet: Datasheet.optional(),
});
export type WaterfallState = z.infer<typeof WaterfallState>;

export const DEFAULT_WATERFALL: WaterfallState = {
  widthPt: 864,
  heightPt: 392,
  unitPrefix: "",
  unitSuffix: "",
  series: [
    { name: "Product", color: "#64748B" },
    { name: "Services", color: "#CBD5E1" },
  ],
  totalColor: "#2563EB",
  columns: [
    { label: "B2B", kind: "step", values: [14, 7] },
    { label: "B2C", kind: "step", values: [20, 9] },
    { label: "Revenue", kind: "total" },
    { label: "COGS", kind: "step", values: [-10, -5] },
    { label: "Gross margin", kind: "total" },
    { label: "SG&A", kind: "step", values: [-7, -5] },
    { label: "EBIT", kind: "total" },
  ],
  arrows: [{ from: "Revenue", to: "Gross margin", mode: "percent" }],
};

type Piece = { lo: number; hi: number; value: number; series: number };
/** A column in values: where it starts and ends, its labelled change and its floating pieces. */
type Col = {
  label: string;
  kind: "step" | "total";
  start: number;
  end: number;
  /** The change it labels: its values' sum, even when it runs reversed. */
  net: number;
  pieces: Piece[];
  restart: boolean;
  lo: number;
  hi: number;
};

/** Runs the columns into floating pieces; a total's series index is the series count. */
function solve(state: WaterfallState): Col[] {
  let running = 0;
  return state.columns.map((col) => {
    const restart = col.kind === "step" && !!col.restart;
    if (restart) running = 0;
    const start = col.kind === "total" ? 0 : running;
    const pieces: Piece[] = [];
    if (col.kind === "total")
      pieces.push({ lo: Math.min(0, running), hi: Math.max(0, running), value: running, series: state.series.length });
    else {
      let up = running;
      let down = running;
      col.values.forEach((value, series) => {
        if (!value) return;
        const v = col.reversed ? -value : value;
        const lo = v > 0 ? up : down + v;
        pieces.push({ lo, hi: lo + Math.abs(v), value, series });
        if (v > 0) up += v;
        else down += v;
        running += v;
      });
    }
    const net = col.kind === "total" ? running : col.values.reduce((a, v) => a + v, 0);
    const lo = Math.min(start, running, ...pieces.map((p) => p.lo));
    const hi = Math.max(start, running, ...pieces.map((p) => p.hi));
    return { label: col.label, kind: col.kind, start, end: running, net, pieces, restart, lo, hi };
  });
}

/** A column drawn as one bar from zero: a total, or a lone first value. */
const onBase = (c: Col) => c.kind === "total" || (c.start === 0 && c.pieces.length === 1);
/** A floating column of one piece: its value may sit outside it. */
const lone = (c: Col) => !onBase(c) && c.pieces.length === 1;
/** A column labelled at its end with its change: totals, columns from zero, and every step with `stepTotals`. */
const endLabelled = (state: WaterfallState, c: Col) => c.kind === "total" || c.start === 0 || !!state.stepTotals;
/** A total is labelled on its top even when it is negative. */
const labelUp = (c: Col) => c.net >= 0 || c.kind === "total";

const totalColor = (state: WaterfallState) => state.totalColor || COLORS.fallback;
/** A piece's fill; a floating step piece takes the rise or fall colour of its sign when the chart has `stepColors`. */
const colorOf = (state: WaterfallState, p: Piece, floating = false) =>
  floating && state.stepColors && p.series < state.series.length
    ? p.value > 0 ? state.stepColors.increase : state.stepColors.decrease
    : (state.series[p.series]?.color ?? totalColor(state));
const showsLegend = (state: WaterfallState) => state.showLegend ?? state.series.length > 1;

/** Legend entries: every series, and the totals only when their colour is not a series colour. */
function legendItems(state: WaterfallState, cols: Col[]) {
  const total = totalColor(state);
  const signed = state.stepColors;
  // With rise and fall colours a series keeps its entry only where a column on the baseline shows its colour.
  const shown = signed
    ? [
        ...state.series.filter((_, si) => cols.some((c) => c.kind === "step" && onBase(c) && c.pieces[0]?.series === si)),
        ...(cols.some((c) => !onBase(c) && c.pieces.some((p) => p.value > 0)) ? [{ name: "Increase", color: signed.increase }] : []),
        ...(cols.some((c) => !onBase(c) && c.pieces.some((p) => p.value < 0)) ? [{ name: "Decrease", color: signed.decrease }] : []),
      ]
    : state.series;
  const own = shown.some((x) => x.color.toLowerCase() === total.toLowerCase());
  return [...shown, ...(own ? [] : [{ name: "Subtotal / Total", color: total }])].map((s) => ({
    text: s.name,
    color: s.color,
    swatch: "square" as const,
  }));
}

/**
 * Native stacked-column series in axis coordinates: a hidden base, then each series split four ways so Office stacks
 * a column's positives up from its start level and its negatives down from it, on either side of zero.
 */
function nativeSeries(state: WaterfallState, cols: Col[], t: (v: number) => number): NativeSeries[] {
  const logical = [...state.series, { name: "Total", color: totalColor(state) }];
  const L = logical.length;
  const signed = state.stepColors;
  const colorIn = (tag: string, si: number) =>
    signed && si < state.series.length ? (tag.startsWith("+") ? signed.increase : signed.decrease) : logical[si]!.color;
  const group = (tag: string, reversed: boolean) => {
    const own = logical.map((s, si) => ({ name: `${s.name} ${tag}`, color: colorIn(tag, si), values: [] as number[] }));
    return reversed ? own.reverse() : own;
  };
  const tags = ["- above", "+ above", "+ below", "- below"];
  const out: NativeSeries[] = [
    { name: "Base +", color: null, values: [], pointColors: [] },
    { name: "Base -", color: null, values: [], pointColors: [] },
    ...tags.flatMap((tag, g) => group(tag, g % 2 === 0)),
  ];
  const slot = (tag: string, si: number) => {
    const g = tags.indexOf(tag);
    return 2 + g * L + (g % 2 === 0 ? L - 1 - si : si);
  };
  for (const col of cols) {
    const row = new Array<number>(out.length).fill(0);
    const base = onBase(col);
    const visible = base ? colorOf(state, col.pieces[0] ?? { lo: 0, hi: 0, value: 0, series: L - 1 }) : null;
    out[0]!.pointColors!.push(visible);
    out[1]!.pointColors!.push(visible);
    if (base) {
      row[0] = Math.max(0, t(col.end));
      row[1] = Math.min(0, t(col.end));
    } else {
      row[0] = Math.max(0, t(col.lo));
      row[1] = Math.min(0, t(col.hi));
      for (const pc of col.pieces) {
        const [lo, hi] = [t(pc.lo), t(pc.hi)];
        row[slot(pc.value > 0 ? "+ above" : "- above", pc.series)]! += Math.max(0, hi - Math.max(lo, 0));
        row[slot(pc.value > 0 ? "+ below" : "- below", pc.series)]! -= Math.max(0, Math.min(hi, 0) - lo);
      }
    }
    row.forEach((v, i) => out[i]!.values.push(v));
  }
  return out.filter((s) => s.values.some((v) => v !== 0));
}

const decimalsOf = (state: WaterfallState) =>
  state.decimals ?? dataDecimals(state.columns.flatMap((c) => (c.kind === "step" ? c.values : [])));
const formatter = (state: WaterfallState) => (v: number, o?: LabelOverride) =>
  fmtVal(v, o?.prefix ?? state.unitPrefix ?? "", o?.suffix ?? state.unitSuffix ?? "", o?.decimals ?? decimalsOf(state));

/** A column's level for an arrow end: the level it ends at, or its top or bottom. */
const levelOf = (c: Col, end?: "top" | "bottom") =>
  end === "top" ? Math.max(c.start, c.end) : end === "bottom" ? Math.min(c.start, c.end) : c.end;

/** Difference arrows resolved to columns, their texts measured as pills, and CAGR arrows. */
function arrowsOf(state: WaterfallState, cols: Col[], fs: number) {
  const fmt = formatter(state);
  const at = (label: string) => cols.findIndex((c) => c.label === label);
  const diffs = state.arrows.flatMap((arrow, n) => {
    const [i, j] = [at(arrow.from), at(arrow.to)];
    if (i < 0 || j < 0) return [];
    const [a, b] = [levelOf(cols[i]!, arrow.fromEnd), levelOf(cols[j]!, arrow.toEnd)];
    const delta = b - a;
    // % of datasheet 100%: the from category's 100%= value, else its level.
    const of = state.columns[i]!.hundred ?? Math.abs(a);
    const sign = delta > 0 ? "+" : "";
    const text = arrow.mode === "percent" ? `${sign}${of ? Math.round((delta / of) * 100) : 0}%` : sign + fmt(delta);
    const m = measure(text, { size: fs });
    return [{ n, i, j, a, b, text, m, ...pillOf(m), total: arrow.kind === "total" && i !== j }];
  });
  const cagrs = (state.cagrArrows ?? []).flatMap((spec, n) => {
    const [i, j] = [at(spec.from), at(spec.to)];
    if (i < 0 || j < 0 || i === j) return [];
    // A CAGR reads a step's own change and a total's level.
    const [v0, v1] = [cols[i]!, cols[j]!].map((c) => (c.kind === "total" ? c.end : c.net)) as [number, number];
    const g = cagrOf(v0, v1, spec, Math.abs(j - i));
    if (!g) return [];
    const text = cagrText(g);
    return [makeArrow(`g${n}`, "cagr", endOf(cols, i, 1), endOf(cols, j, 1), 1, text, fs, false, spec.caption)];
  });
  return { levels: diffs.filter((d) => !d.total), totals: diffs.filter((d) => d.total), cagrs };
}

type LevelArrow = ReturnType<typeof arrowsOf>["levels"][number];

/** An arrow end at column i's free end on side `dir`. */
const endOf = (cols: Col[], i: number, dir: Dir): End => ({ ci: i, u: i, value: cols[i]!.end, at: dir > 0 ? cols[i]!.hi : cols[i]!.lo });

/** A difference arrow bridging its columns: under them when none in its span stands above zero, else over them. */
function bridge(cols: Col[], d: LevelArrow, fs: number): Arrow {
  const [lo, hi] = [Math.min(d.i, d.j), Math.max(d.i, d.j)];
  const dir: Dir = cols.slice(lo, hi + 1).every((c) => c.hi <= EPS) ? -1 : 1;
  return makeArrow(`a${d.n}`, "diff", endOf(cols, d.i, dir), endOf(cols, d.j, dir), dir, d.text, fs);
}

/**
 * The gap each level arrow's shaft stands in (right of column k; the last column's is outside the plot), or null
 * when it bridges over instead. Its legs run level from its columns' sides to the shaft, so each must pass clear of
 * every column between, `block(m)` being column m's bar and labels on the page (`y` maps a value there); an inner
 * gap holds one shaft per stretch, the outside one stacks them, and a shaft passes clear of labels (`shaftMeets`). Right of the right column first, then further right,
 * then between the two.
 */
function routes(
  cols: Col[], levels: LevelArrow[], y: (v: number) => number, block: (m: number) => [number, number], shaftMeets = (_k: number, _y0: number, _y1: number) => false,
  holdsPill = (_k: number, _a: LevelArrow, _y0: number, _y1: number) => true,
): (number | null)[] {
  const n = cols.length;
  const used: { k: number; lo: number; hi: number }[] = [];
  const range = (a: number, b: number) => Array.from({ length: Math.max(0, b - a + 1) }, (_x, i) => a + i);
  return levels.map((a) => {
    const [ya, yb] = [y(a.a), y(a.b)];
    const [lo, hi] = [Math.min(a.i, a.j), Math.max(a.i, a.j)];
    const clear = (m: number, at: number, k: number) =>
      (k >= m ? range(m + 1, k) : range(k + 1, m - 1)).every((c) => at <= block(c)[0] + EPS || at >= block(c)[1] - EPS);
    const free = (k: number) =>
      k === n - 1 ||
      (!used.some((u) => u.k === k && u.lo <= Math.max(ya, yb) && Math.min(ya, yb) <= u.hi) &&
        !shaftMeets(k, Math.min(ya, yb), Math.max(ya, yb)) &&
        holdsPill(k, a, Math.min(ya, yb), Math.max(ya, yb)));
    const gaps = [...range(hi, n - 1), ...range(lo, hi - 1).reverse()];
    const k = gaps.find((k) => free(k) && clear(a.i, ya, k) && clear(a.j, yb, k)) ?? (lo === hi ? hi : null);
    if (k !== null) used.push({ k, lo: Math.min(ya, yb), hi: Math.max(ya, yb) });
    return k;
  });
}

/** The layout, routing the level arrows again until their routes hold on the page they lay out. */
function layout(state: WaterfallState, overlays: readonly Overlay[] = []) {
  let L = fit(state, null, overlays);
  for (let round = 0; round < MAX_ROUNDS; round++) {
    const { cols, bands, s, rooms } = L;
    // Each column's outside labels, as wide as the widest.
    const labels = cols.flatMap((c, m) => {
      const [x, w, top, bot] = [bands.centre(m) - rooms[m]!.wide / 2, rooms[m]!.wide, s.map(c.hi), s.map(c.lo)];
      return [rectAt(x, top - rooms[m]!.above, w, rooms[m]!.above), rectAt(x, bot, w, rooms[m]!.below)];
    });
    const shaftX = (k: number) => bands.start(k) + bands.width + (bands.step - bands.width) / 2;
    const shaftMeets = (k: number, y0: number, y1: number) => {
      const x = shaftX(k);
      return labels.some((r) => r.height > 0 && segmentMeetsRect([{ x, y: y0 }, { x, y: y1 }], inset(r, EPS)));
    };
    // A shaft in an inner gap needs a stretch where its pill, centred on it, is clear of the bars and their labels.
    const bars = cols.map((c, m) => rectAt(bands.start(m), s.map(c.hi), bands.width, s.map(c.lo) - s.map(c.hi)));
    const holdsPill = (k: number, a: LevelArrow, y0: number, y1: number) => {
      const x = shaftX(k);
      const blocked = [...bars, ...labels]
        .filter((r) => r.height > 0 && r.left < x + a.w / 2 && x - a.w / 2 < right(r))
        .map((r) => [r.top - a.h / 2, bottom(r) + a.h / 2] as const)
        .sort((p, q) => p[0] - q[0]);
      let at = y0;
      for (const [lo, hi] of blocked) {
        if (lo > at + EPS) break;
        at = Math.max(at, hi);
      }
      return at <= y1;
    };
    const next = routes(cols, L.arrows.levels, (v) => s.map(v), (m) => [s.map(cols[m]!.hi) - rooms[m]!.above, s.map(cols[m]!.lo) + rooms[m]!.below], shaftMeets, holdsPill);
    if (next.every((k, n) => k === L.routed[n])) break;
    L = fit(state, next, overlays);
  }
  return L;
}

/**
 * The plot, the column bands and the value scale, shared by the scene and the connector points. Guides dock around
 * the plot; the scale is the steepest one that keeps every column, its outside labels and the arrows above it inside.
 */
function fit(state: WaterfallState, given: (number | null)[] | null, overlays: readonly Overlay[]) {
  const fs = fontSizeOf(state);
  const style = { size: fs };
  const pad = em(fs, SPACE.pad);
  const frame = rectAt(0, 0, state.widthPt, state.heightPt);
  const cols = solve(state);
  const fmt = formatter(state);
  const arrows = arrowsOf(state, cols, fs);
  // First routed by the bars alone.
  const routed = given ?? routes(cols, arrows.levels, (v) => -v, (m) => [-cols[m]!.hi, -cols[m]!.lo]);
  const over = [...arrows.totals, ...arrows.levels.filter((_a, n) => routed[n] === null)].map((d) => bridge(cols, d, fs)).concat(arrows.cagrs);
  const half = (1 - SPACE.bandGap) / 2;
  const bandsFor = (plot: Rect) => band(Math.max(1, cols.length), plot.left, right(plot));

  // Category names: one size for all, the largest at which each wraps into its slot.
  const categories = categoryAxis({
    side: state.categoryAxis === "top" ? "top" : "bottom",
    texts: cols.map((c) => {
      const o = findOverride(state.labels, undefined, c.label, "category");
      return o?.hidden ? null : (o?.text ?? c.label);
    }),
    slots: (plot) => cols.map((_c, i) => bandsFor(plot).slot(i)),
    fontSize: fs,
    role: "category",
  });
  const lo = Math.min(0, ...cols.map((c) => c.lo));
  const hi = Math.max(lo + EPS, ...cols.map((c) => c.hi));
  const line = state.valueLine && state.valueLine.value >= lo && state.valueLine.value <= hi ? state.valueLine : null;
  const lineText = line ? measure(line.label ?? fmt(line.value), style) : null;
  const swatch = em(fs, SPACE.swatch);
  // A shaft stands mid-gap; outside the last column, a pad and half its pill past it, each clear of the one before.
  const shafts = (plot: Rect) => {
    const b = bandsFor(plot);
    let last = -Infinity;
    return arrows.levels.map((a, n) => {
      const k = routed[n];
      if (k == null) return NaN;
      if (k < cols.length - 1) return (b.start(k) + b.width + b.start(k + 1)) / 2;
      const x = Math.max(b.start(k) + b.width + pad + a.w / 2, last + pad + a.w / 2);
      last = x + a.w / 2;
      return x;
    });
  };
  const items = showsLegend(state) ? legendItems(state, cols) : [];
  const key = legend(items, fs, state.widthPt * (1 - SPACE.plotShare));
  const seriesW = state.seriesLabels ? Math.max(0, ...state.series.map((s) => lineWidth(s.name, style))) + pad : 0;
  const guides: Guide[] = [
    categories.guide,
    { side: "left", size: () => seriesW },
    {
      side: "right",
      size: (p) =>
        Math.max(
          0,
          ...shafts(p).map((x, n) => (routed[n] === cols.length - 1 ? x + arrows.levels[n]!.w / 2 + pad - right(p) : 0)),
          lineText ? pad + swatch + pad + lineText.width : 0,
        ),
    },
    { side: "right", layer: 1, size: () => (items.length ? pad + key.width : 0) },
  ];
  const { plot, slots } = dock(frame, overlayGuides(overlays, guides), em(fs, SPACE.gap));
  const bands = bandsFor(plot);

  // Value labels and their room at the column ends.
  const endText = (c: Col) => measure(fmt(c.net), style);
  const loneText = (c: Col) => measure(fmt(c.pieces[0]!.value), style);
  const cut = state.valueBreak;
  const cutOk = !!cut && cut.to > cut.from && cut.from >= 0 && cut.to < hi;
  const domainFor = (len: number): Domain =>
    cutOk
      ? { ...broken(lo, hi, cut!, 1, len, em(fs, SPACE.breakGap)), min: lo, max: hi }
      : { min: lo, max: hi, ticks: [], decimals: 0, t: (v) => v };
  const roomsFor = (outside: Set<Col>) =>
    cols.map((c) => {
      let [above, below, wide] = [0, 0, 0];
      if (endLabelled(state, c)) (labelUp(c) ? (above += endText(c).height + pad) : (below += endText(c).height + pad), (wide = endText(c).width));
      if (outside.has(c)) (c.end > c.start ? (above += loneText(c).height + pad) : (below += loneText(c).height + pad), (wide = Math.max(wide, loneText(c).width)));
      return { above, below, wide };
    });
  const topsOf = (rooms: { above: number; below: number }[]): Top[] =>
    cols.flatMap((c, i) => [{ ci: i, v: c.hi, ext: rooms[i]!.above, dir: 1 as const }, { ci: i, v: c.lo, ext: rooms[i]!.below, dir: -1 as const }]);
  const reachesFor = (t: (v: number) => number, rooms: { above: number; below: number }[]) => {
    const up: Reach[] = [{ a: t(0), b: 0 }];
    const down: Reach[] = [{ a: -t(0), b: 0 }];
    cols.forEach((c, i) => (up.push({ a: t(c.hi), b: rooms[i]!.above }), down.push({ a: -t(c.lo), b: rooms[i]!.below })));
    for (const r of arrowReaches(over, topsOf(rooms), t, fs, half)) (r.dir > 0 ? up : down).push(r);
    return { up, down };
  };
  // A lone step's value goes outside until the scale leaves room for it inside; the scale only steepens, so a
  // value once inside stays inside.
  let dom = domainFor(plot.height);
  let outside = new Set(cols.filter(lone));
  let fitted = { k: 0, top: 0 };
  for (let round = 0, len = plot.height; round < MAX_ROUNDS; round++) {
    dom = domainFor(len);
    for (let moved = true; moved; ) {
      const { up, down } = reachesFor(dom.t, roomsFor(outside));
      const k = fitSpan(down, up, plot.height);
      fitted = { k, top: reachAt(up, k) };
      const inside = [...outside].filter((c) => {
        const m = loneText(c);
        return m.width + 2 * pad <= bands.width && m.height <= fitted.k * (dom.t(c.hi) - dom.t(c.lo));
      });
      inside.forEach((c) => outside.delete(c));
      moved = inside.length > 0;
    }
    const next = fitted.k * (dom.t(hi) - dom.t(lo));
    if (!cutOk || Math.abs(next - len) < 0.5) break;
    len = next;
  }
  const yAt = (v: number) => plot.top + fitted.top - fitted.k * dom.t(v);
  const s = scale(dom, yAt(lo), yAt(hi));
  const rooms = roomsFor(outside);
  const fitTo = { t: dom.t, k: fitted.k, top: fitted.top };
  return { fs, pad, frame, plot, slots, cols, bands, s, fmt, arrows, routed, over, half, fitTo, tops: topsOf(rooms), shafts: shafts(plot), categories: categories.specs(plot), key, line, lineText, outside, rooms };
}

type Layout = ReturnType<typeof layout>;

const columnKey = (i: number) => `c${i}`;
const pieceKey = (i: number, p: Piece) => `c${i}s${p.series}`;
/** A column's box from value `lo` to `hi`. */
const boxOf = (L: Layout, i: number, lo: number, hi: number) =>
  rectAt(L.bands.start(i), L.s.map(hi), L.bands.width, L.s.map(lo) - L.s.map(hi));
/** The pieces as drawn: one bar from zero for a column on the base. */
const drawnPieces = (c: Col) => (onBase(c) ? [{ ...c.pieces[0]!, lo: Math.min(0, c.end), hi: Math.max(0, c.end) }] : c.pieces);

/** The bars, the axis cut, the baseline, connectors, category breaks and the value line. */
function chartMarks(state: WaterfallState, L: Layout): Mark[] {
  const { s, plot, bands, cols, pad, fs } = L;
  const bars: Mark[] = cols.flatMap((c, i) =>
    drawnPieces(c).map((p): Mark => ({ kind: "rect", role: "bar", key: pieceKey(i, p), rect: boxOf(L, i, p.lo, p.hi), fill: colorOf(state, p, !onBase(c)) })),
  );
  const marks: Mark[] = [
    {
      kind: "native",
      role: "bars",
      plot,
      chart: {
        type: "bars",
        categories: cols.map((c) => c.label),
        series: nativeSeries(state, cols, s.t),
        options: { type: "ColumnStacked", min: s.invertT(bottom(plot)), max: s.invertT(plot.top), gapWidth: (SPACE.bandGap / (1 - SPACE.bandGap)) * 100 },
      },
      drawn: bars,
    },
  ];
  marks.push(...cutMarks(s, cols.map((c, i) => ({ u0: bands.start(i), u1: bands.start(i) + bands.width, lo: c.lo, hi: c.hi })), fs, (x, y) => ({ x, y })));
  const y0 = s.map(0);
  marks.push(line({ x: plot.left, y: y0 }, { x: right(plot), y: y0 }, "baseline"));
  const connector = { color: COLORS.ink, weight: STROKE.grid, dash: "dash" as const };
  cols.forEach((c, i) => {
    if (i === 0 || c.restart) return;
    const y = s.map(cols[i - 1]!.end);
    marks.push(line({ x: bands.start(i - 1) + bands.width, y }, { x: bands.start(i), y }, "connector", connector));
  });
  const breaks = (state.categoryBreaks ?? []).map((l) => cols.findIndex((c) => c.label === l)).filter((i) => i > 0);
  marks.push(...categoryBreakMarks(breaks.map((i) => bands.start(i) - (bands.step - bands.width) / 2), y0, fs, (x, y) => ({ x, y }), false));
  if (L.line) {
    const y = s.map(L.line.value);
    const color = L.line.color ?? COLORS.ink;
    const sw = em(fs, SPACE.swatch);
    marks.push(
      { ...line({ x: plot.left, y }, { x: right(plot), y }, "value-line", { color, weight: STROKE.axis, dash: "dash" }, "vl"), breaks: true },
      // A pointer at the line's end: Office's left arrow, all head.
      { kind: "rect", role: "value-pointer", key: "vl", rect: rectAt(right(plot) + pad, y - sw / 2, sw, sw), fill: color, preset: "LeftArrow", adjustments: [1, 1] },
    );
  }
  return marks;
}


/** Difference and CAGR arrows, and a pill label for each that slides along its own arrow. */
function arrowMarks(L: Layout): { marks: Mark[]; specs: LabelSpec[]; pills: Map<string, Pill> } {
  const { s, bands, fs, arrows, routed, plot, fitTo } = L;
  const marks: Mark[] = [];
  const specs: LabelSpec[] = [];
  const pills = new Map<string, Pill>();
  const leg = { color: COLORS.ink, weight: STROKE.leader, dash: "dash" as const };
  arrows.levels.forEach((a, n) => {
    const k = routed[n];
    if (k == null) return;
    const x = L.shafts[n]!;
    const key = `a${a.n}`;
    const [ya, yb] = [s.map(a.a), s.map(a.b)];
    // Each leg leaves its column from the side facing the shaft.
    for (const [i, y] of [[a.i, ya], [a.j, yb]] as const)
      marks.push(line({ x: k >= i ? bands.start(i) + bands.width : bands.start(i), y }, { x, y }, "arrow-leg", leg, key));
    marks.push(arrow({ x, y: ya }, { x, y: yb }, key));
    pills.set(key, a);
    specs.push(pillSpec(key, a, { x, y: ya }, { x, y: yb }, fs));
  });
  const at = (e: End, o: number) => ({ x: bands.centre(0) + e.u * bands.step, y: plot.top + fitTo.top - o });
  const over = overMarks(L.over, L.tops, fitTo.t, fitTo.k, 0, at, fs, L.half);
  over.pills.forEach((p, key) => pills.set(key, p));
  return { marks: [...marks, ...over.marks], specs: [...specs, ...over.specs], pills };
}

/** Every value, category, series and value-line label: one spec each, in preference order of spots. */
function labelSpecs(state: WaterfallState, L: Layout): LabelSpec[] {
  const { s, cols, fs, pad, frame } = L;
  const style = { size: fs };
  const oneLine = (text: string) => labelShapes(text, style).filter((m) => m.lines.length === 1);
  const specs: LabelSpec[] = [];
  const cut = s.cut && { top: s.mapT(s.t(s.cut.from) + s.cut.gap), bottom: s.mapT(s.t(s.cut.from)) };
  cols.forEach((c, i) => {
    const box = boxOf(L, i, c.lo, c.hi);
    if (!onBase(c))
      for (const p of c.pieces) {
        const series = state.series[p.series]?.name;
        const o = findOverride(state.labels, series, c.label);
        // A segment of a stack shows its size; a lone step shows its signed change, inside or out.
        const text = o?.text ?? L.fmt(lone(c) ? p.value : Math.abs(p.value), o);
        const r = boxOf(L, i, p.lo, p.hi);
        const fill = colorOf(state, p, true);
        const key = pieceKey(i, p);
        if (o?.placement && !o.hidden) {
          // Dragged outside the column: beside its end, a leader into the column.
          const at = beside(box, measure(text, style), o.placement, fs);
          const from = o.placement === "above" ? { x: centre(box).x, y: bottom(at.box) } : { x: centre(box).x, y: at.box.top };
          const into = o.placement === "above" ? box.top + pad : bottom(box) - pad;
          specs.push({ id: key, text, key, color: COLORS.ink, candidates: [at], fixed: { ...at, leader: [from, { x: from.x, y: into }] } });
          continue;
        }
        // Inside the piece, clear of the cut when part of it holds the label; a lone step also beside its end.
        const parts = cut && r.top < cut.top && bottom(r) > cut.bottom
          ? [rectAt(r.left, r.top, r.width, cut.top - r.top), rectAt(r.left, cut.bottom, r.width, bottom(r) - cut.bottom), r]
          : [r];
        const shapes = oneLine(text);
        const inside = parts.flatMap((part, k) =>
          shapes
            .filter((m) => m.width + 2 * pad <= part.width && m.height <= part.height)
            .map((m) => ({ ...centred(centre(part), m, em(fs, LABEL_COST.rank * k + LABEL_COST.shape * m.rank)), color: isDark(fill) ? COLORS.onDark : COLORS.ink })),
        );
        const outside = lone(c) ? shapes.map((m) => beside(r, m, c.end > c.start ? "above" : "below", fs, em(fs, LABEL_COST.leader + LABEL_COST.shape * m.rank))) : [];
        const home = centred(centre(r), measure(text, style)).box;
        specs.push(...withOverride({ id: key, text, key, color: COLORS.ink, candidates: [...inside, ...outside], home }, o));
      }
    if (endLabelled(state, c)) {
      const o = findOverride(state.labels, undefined, c.label);
      const text = o?.text ?? L.fmt(c.net, o);
      const up = labelUp(c);
      const anchor = { x: centre(box).x, y: up ? box.top : bottom(box), r: 0 };
      const candidates = around(anchor, oneLine(text), frame, fs, [{ x: 0, y: up ? -1 : 1 }]);
      specs.push(...withOverride({ id: columnKey(i), text, key: columnKey(i), color: COLORS.ink, candidates }, o));
    }
  });
  specs.push(...L.categories);
  // Each series' name left of the first column it shows in, level with its piece.
  if (state.seriesLabels)
    state.series.forEach((x, si) => {
      const i = cols.findIndex((c) => c.pieces.some((p) => p.series === si));
      const p = i < 0 ? undefined : drawnPieces(cols[i]!).find((q) => q.series === si);
      if (!p) return;
      const r = boxOf(L, i, p.lo, p.hi);
      const candidates = oneLine(x.name).map((m) => beside(r, m, "left", fs, em(fs, LABEL_COST.shape * m.rank)));
      specs.push({ id: `series${si}`, text: x.name, key: pieceKey(i, p), color: COLORS.ink, candidates });
    });
  if (L.line && L.lineText) {
    const y = s.map(L.line.value);
    const m = L.lineText;
    const x = right(L.plot) + pad + em(fs, SPACE.swatch) + pad;
    const at: Candidate = { box: rectAt(x, y - m.height / 2, m.width, m.height), text: m, align: "left", cost: 0 };
    specs.push({ id: "vl", text: m.lines.join(" "), key: "vl", color: L.line.color ?? COLORS.ink, candidates: [at] });
  }
  return specs;
}

/** Both horizontal directions share the vertical waterfall's running totals and native series. */
function horizontalLayout(state: WaterfallState, overlays: readonly Overlay[] = []) {
  const cols = solve(state),
    fs = fontSizeOf(state),
    pad = em(fs, SPACE.pad),
    fmt = formatter(state);
  const frame = rectAt(0, 0, state.widthPt, state.heightPt);
  const names = Math.min(
    frame.width * (1 - SPACE.plotShare),
    Math.max(...cols.map((c) => measure(c.label, { size: fs }).width)) + 2 * pad,
  );
  const values = Math.max(...cols.map((c) => measure(fmt(c.net), { size: fs }).width)) + 2 * pad;
  const diff = arrowsOf(state, cols, fs);
  const arrows = [...diff.levels, ...diff.totals];
  const tracks = arrows.map((a) => a.m.width + 2 * pad);
  const key = legend(showsLegend(state) ? legendItems(state, cols) : [], fs, frame.width, true);
  const guides = overlayGuides(overlays, [
    { side: "left", size: () => names },
    { side: "right", size: () => values + tracks.reduce((a, b) => a + b, 0) },
    { side: "top", size: () => (state.valueLine ? fs * 2 : 0) },
    { side: "bottom", size: () => key.height },
  ]);
  const { plot, slots } = dock(frame, guides, pad);
  const lo = Math.min(0, ...cols.map((c) => c.lo)),
    hi = Math.max(0, ...cols.map((c) => c.hi));
  const max = hi === lo ? 1 : hi;
  const x = scale(linear(lo, max, 2, { min: lo, max }), plot.left, right(plot)).map;
  const bands = band(cols.length, plot.top, bottom(plot));
  const row = (i: number) => (state.reverseRows ? cols.length - 1 - i : i);
  const y = (i: number) => bands.centre(row(i));
  const box = (i: number, a: number, b: number) => rectAt(x(a), bands.start(row(i)), x(b) - x(a), bands.width);
  return { cols, fs, pad, fmt, frame, plot, slots, lo, hi: max, x, bands, y, box, arrows, values, tracks, key };
}

function horizontalScene(state: WaterfallState, overlays: readonly Overlay[]): Scene {
  const { cols, fs, pad, fmt, frame, plot, slots, lo, hi, x, bands, y, box, arrows, values, tracks, key } =
    horizontalLayout(state, overlays);
  const drawn: Mark[] = [],
    specs: LabelSpec[] = [];
  const marks: Mark[] = [
    {
      kind: "native",
      role: "bars",
      plot,
      drawn,
      chart: {
        type: "bars",
        categories: cols.map((c) => c.label),
        series: nativeSeries(state, cols, (v) => v),
        options: {
          type: "BarStacked",
          reverseCategories: !state.reverseRows,
          min: lo,
          max: hi,
          gapWidth: (SPACE.bandGap / (1 - SPACE.bandGap)) * 100,
        },
      },
    },
  ];
  const connector = { color: COLORS.ink, weight: STROKE.grid, dash: "dash" as const };
  marks.push(line({ x: x(0), y: plot.top }, { x: x(0), y: bottom(plot) }, "baseline"));
  const add = (id: string, text: string, candidates: Candidate[], role: string, color: string = COLORS.ink) =>
    specs.push({ id, key: id, text, role, color, candidates });
  cols.forEach((c, i) => {
    const name = labelShapes(c.label, { size: fs }).map((m) => beside(box(i, lo, lo), m, "left", fs));
    add("cat" + i, c.label, name, "category");
    if (i && !c.restart) {
      const u = x(cols[i - 1]!.end),
        d = state.reverseRows ? -1 : 1;
      marks.push(
        line(
          { x: u, y: y(i - 1) + (d * bands.width) / 2 },
          { x: u, y: y(i) - (d * bands.width) / 2 },
          "connector",
          connector,
        ),
      );
    }
    for (const p of drawnPieces(c)) {
      if (p.hi === p.lo) continue;
      const r = box(i, p.lo, p.hi),
        fill = colorOf(state, p, !onBase(c)),
        id = pieceKey(i, p);
      drawn.push({ kind: "rect", role: "bar", rect: r, fill, key: id });
      if (!onBase(c)) {
        const text = fmt(p.value),
          m = measure(text, { size: fs });
        const inside =
          m.width + 2 * pad <= r.width && m.height <= r.height
            ? [{ ...centred(centre(r), m), color: isDark(fill) ? COLORS.onDark : COLORS.ink }]
            : [];
        add(id, text, [...inside, beside(r, m, "right", fs, pad), beside(r, m, "left", fs, 2 * pad)], "value");
      }
    }
    if (endLabelled(state, c) || !c.pieces.length) {
      const text = fmt(c.net),
        m = measure(text, { size: fs }),
        r = box(i, c.lo, c.hi);
      add(columnKey(i), text, [beside(r, m, "right", fs), beside(r, m, "left", fs, pad)], "total");
    }
  });
  const rule = state.valueLine;
  if (rule && rule.value >= lo && rule.value <= hi) {
    const at = x(rule.value),
      color = rule.color ?? COLORS.ink;
    marks.push({
      ...line({ x: at, y: plot.top }, { x: at, y: bottom(plot) }, "value-line", {
        ...connector,
        color,
        weight: STROKE.axis,
      }),
      breaks: true,
    });
    if (rule.label)
      add(
        "vl",
        rule.label,
        [centred({ x: at, y: plot.top - fs }, measure(rule.label, { size: fs }))],
        "value-line-label",
        color,
      );
  }
  let cursor = right(plot) + values;
  arrows.forEach((a, i) => {
    const u = cursor + tracks[i]! / 2;
    cursor += tracks[i]!;
    const from = { x: u, y: y(a.i) },
      to = { x: u, y: y(a.j) };
    marks.push(
      { ...line({ x: x(a.a), y: from.y }, from, "extension", connector), breaks: true },
      { ...line({ x: x(a.b), y: to.y }, to, "extension", connector), breaks: true },
      { ...line(from, to, "arrow", { color: COLORS.ink, weight: STROKE.axis, arrow: true }), breaks: true },
    );
    add("delta" + i, a.text, [centred({ x: u, y: (from.y + to.y) / 2 }, a.m)], "difference");
  });
  if (key.height) marks.push(...key.marks({ x: frame.left + pad, y: slots.at(-1)!.top }));
  applyOverlays(
    overlays,
    slots,
    {
      plot,
      frame,
      fontSize: fs,
      anchor(category, series) {
        const i = cols.findIndex((c) => c.label === category);
        if (i >= 0 && series === undefined) return { x: x(cols[i]!.end), y: y(i) };
      },
    },
    marks,
    specs,
  );
  const placed = place(specs, marks, frame, fs);
  marks.push(...labelMarks(placed));
  return { width: frame.width, height: frame.height, marks: breakUnder(marks, placed), dropped: placed.dropped };
}

/** A stacked waterfall as a scene: native stacked columns with a hidden base, connectors, arrows, placed labels. */
export function waterfallScene(state: WaterfallState, overlays: readonly Overlay[] = []): Scene {
  if (state.orientation==="bar") return horizontalScene(state,overlays);
  const L = layout(state, overlays);
  const marks = chartMarks(state, L);
  const arrows = arrowMarks(L);
  marks.push(...arrows.marks);
  const dropped: Dropped[] = [];
  if (L.key.height) {
    const legendSlot = L.slots.at(-1)!;
    const entries = fitEntries(L.key.marks({ x: legendSlot.left + L.pad, y: L.plot.top }), L.frame, "no room in the legend");
    marks.push(...entries.marks);
    dropped.push(...entries.dropped);
  }
  const specs = [...labelSpecs(state, L), ...arrows.specs];
  applyOverlays(overlays, L.slots, {
    plot: L.plot, frame: L.frame, fontSize: L.fs,
    anchor(category, series) {
      const i = L.cols.findIndex(c => c.label === category);
      const c = L.cols[i];
      if (!c || series !== undefined) return;
      return { x: L.bands.centre(i), y: L.s.map(c.end) };
    },
  }, marks, specs);
  const placement = place(specs, marks, L.frame, L.fs);
  const isPill = (p: Placed) => arrows.pills.has(p.spec.id);
  const all = [...withPills(marks, placement.placed.filter(isPill), arrows.pills), ...labelMarks({ placed: placement.placed.filter((p) => !isPill(p)), dropped: [] })];
  return { width: state.widthPt, height: state.heightPt, marks: breakUnder(all, placement), dropped: [...dropped, ...placement.dropped] };
}

export function renderWaterfall(slide: Slide, state: WaterfallState): void {
  emit(waterfallScene(state), slide);
}

/** Where a universal connector can attach: the top and bottom corners of each column. */
export function waterfallPoints(state: WaterfallState): ConnectPoint[] {
  if(state.orientation==="bar"){
    const {cols,box}=horizontalLayout(state);
    return cols.flatMap((c,i)=>{
      const r=box(i,c.lo,c.hi);
      return ["top","bottom"].flatMap((edge,k)=>["a","b"].map((end,j)=>({
        id:c.label+"|"+edge+"|"+end,label:c.label+" · "+(k?"left":"right")+" "+(j?"bottom":"top"),
        x:k?r.left:right(r),y:j?bottom(r):r.top,
      })));
    });
  }
  const L = layout(state);
  return L.cols.flatMap((c, i) => {
    const box = boxOf(L, i, c.lo, c.hi);
    const pair = (id: string, y: number): ConnectPoint[] => [
      { id: `${c.label}|${id}|a`, label: `${c.label} · ${id} left`, x: box.left, y },
      { id: `${c.label}|${id}|b`, label: `${c.label} · ${id} right`, x: right(box), y },
    ];
    return [...pair("top", box.top), ...pair("bottom", bottom(box))];
  });
}

export const waterfallComponent: PptxComponent<WaterfallState> = {
  type: "reducto.waterfall",
  fallback: (state) => chartFallback(state, (slide) => renderWaterfall(slide, state)),
};
