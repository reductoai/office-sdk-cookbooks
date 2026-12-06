// The column family's numbers: stacks, shares, clusters and totals. No geometry.
import { type StackedColumnState, layoutOf, orderedColumns } from "../column-state.ts";
import { isLine, isLineChart, isNet, isTable, lineLegend } from "../lines.ts";
import { dataDecimals, fmtVal } from "../shared.ts";

/** One bar piece in values: a stack segment, or a whole bar of a cluster. */
export type Seg = { si: number; ci: number; value: number; lo: number; hi: number; slot: number };

export type Col = {
  label: string;
  /** Pieces from the axis outward (stacked) or along the band (clustered). */
  segs: Seg[];
  lo: number;
  hi: number;
  /** The signed sum of its bar values; a 100% column's 100%= value. */
  total: number;
  /** What a segment's percent label divides by. */
  denom: number;
};

export type LabelMode = NonNullable<StackedColumnState["segmentLabels"]>;

const sum = (xs: number[]) => xs.reduce((a, v) => a + v, 0);

export type LegendPosition = NonNullable<StackedColumnState["legendPosition"]>;

/**
 * Where the chart puts its legend, and the places it can: series names need a free end, which a cluster has not;
 * a bar chart's right side holds its totals. Line and area charts take any.
 */
export function legendOf(state: StackedColumnState): { at: LegendPosition; offered: LegendPosition[] } {
  if (isLineChart(state)) return { at: lineLegend(state), offered: ["top", "bottom", "right", "series", "none"] };
  const bars = state.series.filter((s) => !isLine(s) && !isNet(s) && !isTable(s)).length;
  const lines = state.series.some(isLine);
  const clustered = layoutOf(state) === "clustered";
  const bar = state.orientation === "bar";
  const asked = state.legendPosition ?? (bars < 2 ? "none" : lines ? "right" : "series");
  const free = asked === "series" && clustered ? "right" : asked;
  const at = free === "right" && bar ? "top" : free;
  const offered: LegendPosition[] = ["top", "bottom", ...(bar ? [] : ["right" as const]), ...(clustered ? [] : ["series" as const]), "none"];
  return { at, offered };
}

export function columnData(state: StackedColumnState) {
  const layout = layoutOf(state);
  const series = state.series;
  const barIdx = series.flatMap((s, i) => (isLine(s) || isNet(s) || isTable(s) ? [] : [i]));
  // Only bars take shares: lines alone keep their values.
  const is100 = layout === "100%" && barIdx.length > 0;
  const clustered = layout === "clustered";
  const bar = state.orientation === "bar";
  const cats = orderedColumns(state);
  // A column's first row stacks on top and a bar's first row at the axis; a cluster runs in sheet order.
  const order = (state.segmentOrder === "reverse") !== (clustered || bar) ? barIdx : [...barIdx].reverse();
  const lines = series.flatMap((s, i) => (isLine(s) ? [i] : []));
  const nets = series.flatMap((s, i) => (isNet(s) ? [i] : []));
  const tables = bar ? [] : series.flatMap((s, i) => (isTable(s) ? [i] : []));
  const value = (ci: number, si: number) => cats[ci]!.values[si] ?? null;

  const cols: Col[] = cats.map((c, ci) => {
    const vs = order.map((si) => value(ci, si) ?? 0);
    const positive = sum(vs.map((v) => Math.max(0, v)));
    const denom = is100 ? (c.hundred && c.hundred > 0 ? c.hundred : positive) : clustered ? positive : sum(vs.map(Math.abs));
    let [up, down] = [0, 0];
    const segs = order.flatMap((si, slot): Seg[] => {
      const v = value(ci, si);
      if (!v) return [];
      if (clustered) return [{ si, ci, value: v, lo: Math.min(0, v), hi: Math.max(0, v), slot }];
      if (is100) {
        if (v < 0 || !denom) return [];
        const h = v / denom;
        return [{ si, ci, value: v, lo: up, hi: (up += h), slot: 0 }];
      }
      return v > 0 ? [{ si, ci, value: v, lo: up, hi: (up += v), slot: 0 }] : [{ si, ci, value: v, lo: (down += v), hi: down - v, slot: 0 }];
    });
    const lo = Math.min(0, ...segs.map((s) => s.lo));
    const hi = Math.max(0, ...segs.map((s) => s.hi));
    return { label: c.label, segs, lo, hi, total: is100 ? (c.hundred ?? positive) : sum(vs), denom };
  });

  const decimals = state.decimals ?? dataDecimals(cats.flatMap((c) => c.values));
  const unit = { prefix: state.unitPrefix ?? "", suffix: state.unitSuffix ?? "", decimals };
  const fmt = (v: number, o?: { prefix?: string; suffix?: string; decimals?: number }) =>
    fmtVal(v, o?.prefix ?? state.unitPrefix ?? "", o?.suffix ?? state.unitSuffix ?? "", o?.decimals ?? decimals);
  // A 100%= cell prints with that row's own decimals.
  const hundredDecimals = state.decimals ?? dataDecimals(cols.map((c) => c.total));
  const fmtTotal = (v: number) => (is100 ? fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", hundredDecimals) : fmt(v));

  // A lone series is the whole of every stack, so it shows values rather than 100%.
  const asked: LabelMode = state.segmentLabels ?? (is100 ? "percent" : "value");
  const mode: LabelMode = asked === "percent" && !is100 && barIdx.length === 1 ? "value" : asked;
  /** A series' segment labels: the chart's, or its own Add Labels when the chart shows none. */
  const modeOf = (si: number): LabelMode => (mode === "none" && series[si]?.labels === "all" ? (is100 ? "percent" : "value") : mode);
  const segText = (s: Seg, o?: { prefix?: string; suffix?: string; decimals?: number }) => {
    const d = cols[s.ci]!.denom;
    const pct = `${d > 0 ? Math.round((s.value / d) * 100) : 0}%`;
    const m = modeOf(s.si);
    return m === "none" ? "" : m === "percent" ? pct : m === "value" ? fmt(s.value, o) : `${fmt(s.value, o)} (${pct})`;
  };

  // Totals: on by default for a stacked chart; never for a cluster, a lone series labelled by value, or a 100% chart
  // whose columns all stand for the same amount.
  const showTotals =
    !clustered &&
    barIdx.length > 0 &&
    (state.showTotals ?? layout === "stacked") &&
    !(barIdx.length === 1 && mode === "value") &&
    !(is100 && cols.every((c) => c.total === cols[0]!.total));

  return { state, layout, is100, clustered, bar, series, cats, cols, order, barIdx, lines, nets, tables, unit, fmt, fmtTotal, segText, showTotals };
}

export type ColumnData = ReturnType<typeof columnData>;
