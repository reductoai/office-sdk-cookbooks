import { groupFallback, type PptxComponent } from "@reductoai/pptx/components";
import {
  type Band,
  type PointMap,
  type ValueBreak,
  bandAt,
  bandExtent,
  breakScale,
  clearOfBand,
  drawBreakBand,
  drawCategoryBreak,
  NO_SQUASH,
} from "./breaks.ts";
import {
  type LineFrame,
  type SeriesSpec,
  drawErrorBars,
  drawPointLabels,
  drawProfileLines,
  drawValueAxis,
  drawGridlines,
  isLine,
  isNet,
  isTable,
  linePath,
  niceTicks,
  segmentMeets,
  spread,
  nativeLineStyle,
  nativeMarker,
  tickGutter,
} from "./lines.ts";
import {
  type CaptionSide,
  addCagrArrow,
  addElbowArrow,
  addManagedLegend,
  managedLegendHeight,
  type LegendItem,
  pillHeight,
  pillWidth,
} from "./primitives.ts";
import {
  chartFallback,
  type ConnectPoint,
  type Pt,
  type Rect,
  addLabel,
  addSegment,
  boxesMeet,
  cagrPeriods,
  fmtSignedPct,
  dataDecimals,
  fmtVal,
  fontSizeOf,
  isDark,
  legible,
  wrapLines,
  shrinkFloor,
  fitText,
  noteDropped,
  textWidth,
} from "./shared.ts";

import {
  type ChartLayout,
  type StackedColumnCategory,
  type StackedColumnState,
} from "./column-state.ts";

export * from "./column-state.ts";

type Slide = Parameters<Parameters<typeof groupFallback>[0]>[0];

const CHART_INSET = 4;
const INK = "#000000";

export const layoutOf = (s: StackedColumnState): ChartLayout => {
  const l = s.layout ?? (s.normalized100 ? "100%" : "stacked");
  return s.area && l === "clustered" ? "stacked" : l;
};

/** The sheet's categories in display order: sheet, reverse, or sorted by total (ties keep sheet order). */
function orderedColumns(state: StackedColumnState): StackedColumnCategory[] {
  const order = state.categoryOrder ?? "sheet";
  const cols = [...state.columns];
  if (order === "reverse") return cols.reverse();
  if (order === "sheet") return cols;
  const total = (c: StackedColumnCategory) =>
    c.values.reduce<number>((a, v) => a + Math.max(0, v ?? 0), 0);
  const sign = order === "descending" ? -1 : 1;
  return cols
    .map((c, i) => ({ c, i, t: total(c) }))
    .sort((a, b) => sign * (a.t - b.t) || a.i - b.i)
    .map((x) => x.c);
}

/**
 * The chart is laid out in column space: x runs along the categories from 0 to catLen, y runs down the
 * value axis from 0 (the plot's far end) to valLen (the baseline). `map` puts that frame on the slide.
 */
type Ctx = {
  state: StackedColumnState;
  /** Bounds of a log value axis, or null when linear. */
  log: { lo: number; hi: number } | null;
  logTicks: number[] | null;
  /** Label font size. */
  fs: number;
  bar: boolean;
  area: boolean;
  layout: ChartLayout;
  is100: boolean;
  clustered: boolean;
  columns: StackedColumnCategory[];
  /** Column series, from the baseline out (stacked) or first to last in a cluster. */
  order: number[];
  /** Line series, in sheet order. */
  lines: number[];
  /** Net line series, in sheet order. */
  nets: number[];
  /** Series shown as data table rows under the category names (column charts only). */
  tables: number[];
  segMode: NonNullable<StackedColumnState["segmentLabels"]>;
  showTotals: boolean;
  legendPos: NonNullable<StackedColumnState["legendPosition"]>;
  legendLayout: NonNullable<StackedColumnState["legendLayout"]>;
  gapWidth: number;
  fmt: (v: number) => string;
  totals: number[];
  /** What a 100% column's shares divide by: its 100%= cell, else its total. */
  denoms: number[];
  yMin: number;
  yMax: number;
  catLen: number;
  valLen: number;
  slotW: number;
  /** The top of the element's frame on the slide. */
  frameTop: number;
  /** The value axis title's band over the plot, when it has one. */
  title: { top: number; h: number; gut: number; end: boolean } | null;
  /** Lines a category name may wrap to under a column. */
  catLines: number;
  /** Column-space x of a category: its slot's centre, or its point on an area chart's edge-to-edge axis. */
  xAt: (ci: number) => number;
  /** A line chart's numeric categories (years), spaced by value as think-cell's scatter does; else null. */
  xNum: { values: number[]; min: number; max: number } | null;
  /** Right edge of the last category label drawn, while labels are placed. */
  lastLabelRight?: number;
  /** The one size every category name takes: the smallest any name needs to fit its slot. */
  catFs?: number;
  catStride?: number;
  areaFs?: number;
  /** Rules under the point labels, which knock them out where they cross. */
  rules?: [Pt, Pt][];
  fills?: { rect: Rect; color: string }[];
  stackFs?: number;
  areaSpans?: Record<number, { yTop: number; yBot: number }>[];
  areaEdge: { leftBlocked: boolean; rightBlocked: boolean };
  /** Cluster label inks placed so far, so later labels clear them. */
  clusterInks?: LabelInk[];
  /** Ink boxes of the segment labels placed so far, so a stamped label never covers another. */
  segInk?: Rect[];
  /** A stack's width, or a whole cluster's. */
  barW: number;
  /** The width of one drawn bar: barW for a stack, barW / n in a cluster. */
  unitW: number;
  /** How far past a bar's end its value or total label reaches. */
  labelReach: number;
  /** The room left of the plot for data table row names. */
  tableGut: number;
  /** The room left of a bar chart's plot for category names. */
  catGutter: number;
  /** The slide x of the element's right edge. */
  right: number;
  /** The slide box the legend may use. */
  legendBox: { left: number; top: number; width: number } | null;
  map: PointMap;
  yOf: (v: number) => number;
  squash: (v: number) => number;
  band: Band | null;
  captionSide: CaptionSide;
  /** Per series (sheet index): its CAGR for a Series CAGR arrow, null where it has none. */
  seriesCagr: (number | null)[] | null;
  series: SeriesSpec[];
  /** The secondary scale; null when no line uses it. */
  sec: { min: number; max: number } | null;
  showAxis: boolean;
  onSecondary: (si: number) => boolean;
  yOfSeries: (si: number, v: number) => number;
  fmtSeries: (si: number, v: number) => string;
};

type BarGeom = {
  idx: number;
  label: string;
  cx: number;
  x: number;
  w: number;
  total: number;
  topY: number;
  segTops: number[];
  /** Per series (sheet index): the drawn bar's centre and end, clustered charts only. */
  units: { cx: number; topY: number; value: number }[];
};

/** A column-space box on the slide. */
function boxOf(c: Ctx, x0: number, y0: number, x1: number, y1: number) {
  const a = c.map({ x: x0, y: y0 });
  const b = c.map({ x: x1, y: y1 });
  return {
    left: Math.min(a.x, b.x),
    top: Math.min(a.y, b.y),
    width: Math.abs(b.x - a.x),
    height: Math.abs(b.y - a.y),
  };
}

/** Legend ordered as the stack reads from the top (or a cluster from the first bar), then the lines. */
function legendItems(
  o: Pick<Opts, "series" | "order" | "lines" | "clustered" | "bar"> & Partial<Pick<Opts, "nets">>,
): LegendItem[] {
  const item = (si: number) => ({
    name: o.series[si]!.name,
    color: o.series[si]!.color,
    line: isLine(o.series[si]) || isNet(o.series[si]),
  });
  const cols = o.order.map(item);
  const rest = [...o.lines, ...(o.nets ?? [])].sort((a, b) => a - b);
  return [...(o.clustered || o.bar ? cols : cols.reverse()), ...rest.map(item)];
}

/** A top or bottom legend's band: its wrapped rows plus a gap to the plot. */
function legendHeight(o: Opts, width: number): number {
  if ((o.legendPos !== "top" && o.legendPos !== "bottom") || o.state.series.length === 0) return 0;
  return (
    managedLegendHeight(legendItems(o), width, {
      layout: o.legendLayout,
      fontSize: legendFont(o, width),
    }) + 8
  );
}

/** A legend that would take over a quarter of the chart's height shrinks its type first. */
function legendFont(
  o: Pick<
    Opts,
    "series" | "order" | "lines" | "clustered" | "bar" | "fs" | "legendLayout" | "state"
  >,
  width: number,
): number {
  const items = legendItems(o);
  const floor = shrinkFloor(o.fs);
  let size = o.fs;
  while (
    size > floor &&
    managedLegendHeight(items, width, { layout: o.legendLayout, fontSize: size }) >
      o.state.heightPt * 0.25
  )
    size = Math.max(floor, size - 0.5);
  return size;
}

type Needs = { peak: number; need: number }[];

/** Room past the tallest end for labels and arrows, like think-cell: the tallest bar meets the plot's end. */
/** The least plot height: 50pt, less in a short frame so its arrows stay inside it. */
const plotFloor = (avail: number) => Math.min(50, Math.max(30, avail * 0.3));

function headroom(
  needs: Needs,
  floor: number,
  span: { min: number; max: number },
  avail: number,
): number {
  const yMax = span.max;
  // The plot keeps its floor; arrows that need more run past the frame instead of pushing it out.
  const cap = Math.max(floor, avail - plotFloor(avail));
  let reserve = floor;
  for (let pass = 0; pass < 12; pass++) {
    const scale = Math.max(plotFloor(avail), avail - reserve) / (span.max - span.min || 1);
    const next = Math.max(floor, ...needs.map((n) => n.need - (yMax - n.peak) * scale));
    if (Math.abs(next - reserve) < 0.25) return Math.min(cap, next);
    reserve = next;
  }
  return Math.min(cap, reserve);
}

type Spacing = { cagrClear: number; diffClear: number; cagrStep: number; diffStep: number };

function spacing(bar: boolean, reach: number, fs: number): Spacing {
  return {
    cagrClear: reach > 0 ? reach + 10 : 16,
    diffClear: reach > 0 ? reach + 2 : 8,
    cagrStep: bar ? 56 : pillHeight(fs) + 8,
    diffStep: bar ? 56 : pillHeight(fs) + 4,
  };
}

/** How far an arrow's pill and caption reach past the arrow line. */
function pillReach(bar: boolean, text: string, fs: number, caption?: string): number {
  if (!bar) return caption ? fs * 2.5 : 10;
  return pillWidth(text, fs) / 2 + 2 + (caption ? textWidth(caption, fs) + 6 : 0);
}

/** Room above labeled line points, and above a total that `clearOfLines` lifts over one. */
function lineLabelNeeds(
  o: Opts,
  ends: number[][],
  ptPerUnit: number,
): (Needs[number] & { ci: number })[] {
  if (o.bar || o.clustered) return [];
  const lineH = o.fs * 1.5 + 7;
  const totalH = o.fs * 1.7 + 2;
  return ends.flatMap((row, ci) =>
    o.lines.flatMap((si, k) => {
      const mode = o.series[si]!.labels ?? "none";
      if (mode === "none" || (mode === "last" && ci !== o.columns.length - 1)) return [];
      const line = row[k + 1]!;
      const total = row[0]!;
      const lifted = o.showTotals && Math.abs(line - total) * ptPerUnit < totalH + lineH;
      return [{ ci, peak: Math.max(line, total), need: lifted ? lineH + totalH : lineH }];
    }),
  );
}

function arrowNeeds(
  state: StackedColumnState,
  cols: StackedColumnCategory[],
  ends: number[][],
  sp: Spacing,
  bar: boolean,
): Needs {
  const index = new Map(cols.map((c, i) => [c.label, i]));
  const fs = fontSizeOf(state);
  const needs: Needs = [];
  const spanPeak = (from: string, to: string) => {
    const a = index.get(from);
    const b = index.get(to);
    if (a === undefined || b === undefined || a === b) return undefined;
    return Math.max(...ends.slice(Math.min(a, b), Math.max(a, b) + 1).flat());
  };
  const span = (spec: { from: string; to: string }) => {
    const ends = [index.get(spec.from), index.get(spec.to)];
    return ends.includes(undefined)
      ? null
      : [Math.min(...(ends as number[])), Math.max(...(ends as number[]))];
  };
  const diffs = state.diffArrows.flatMap((spec, i) => {
    const peak = spanPeak(spec.from, spec.to);
    const at = span(spec);
    if (peak === undefined || !at) return [];
    const need =
      sp.diffClear + pillHeight(fs) + i * sp.diffStep + pillReach(bar, "+00%", fs, spec.caption);
    needs.push({ peak, need });
    return [{ peak, need: need + pillHeight(fs) / 2, at }];
  });
  state.cagrArrows.forEach((spec, i) => {
    const peak = spanPeak(spec.from, spec.to);
    const at = span(spec);
    if (peak === undefined || !at) return;
    const above =
      pillReach(bar, "+00% p.a.", fs, spec.caption) + (bar ? 0 : pillHeight(fs) / 2 + 4);
    needs.push({ peak, need: sp.cagrClear + i * sp.cagrStep + above });
    // A CAGR line runs over every difference arrow sharing its columns.
    for (const d of diffs)
      if (d.at[1]! >= at[0]! && d.at[0]! <= at[1]!)
        needs.push({ peak: d.peak, need: d.need + 6 + above });
  });
  return needs;
}

type Opts = Pick<
  Ctx,
  | "state"
  | "series"
  | "bar"
  | "area"
  | "layout"
  | "is100"
  | "clustered"
  | "columns"
  | "order"
  | "lines"
  | "nets"
  | "tables"
  | "segMode"
  | "showTotals"
  | "legendPos"
  | "legendLayout"
  | "gapWidth"
  | "fmt"
  | "totals"
  | "denoms"
  | "captionSide"
  | "seriesCagr"
  | "fs"
> & { peaks: number[]; onSecondary: (si: number) => boolean; fmt2: (v: number) => string };

const sumOf = (values: (number | null)[], idx: number[]) =>
  idx.reduce((acc, si) => acc + Math.max(0, values[si] ?? 0), 0);

/** Each stacked series' CAGR over the first Series CAGR arrow's span, in display order. */
function seriesCagrs(
  state: StackedColumnState,
  columns: StackedColumnCategory[],
  colIdx: number[],
): (number | null)[] | null {
  const sideways = layoutOf(state) === "clustered" || (!state.area && state.orientation === "bar");
  const spec = sideways ? undefined : state.cagrArrows.find((a) => a.seriesLabels);
  const a = columns.findIndex((col) => col.label === spec?.from);
  const b = columns.findIndex((col) => col.label === spec?.to);
  if (!spec || a < 0 || b < 0 || a === b) return null;
  const [lo, hi] = a < b ? [a, b] : [b, a];
  return state.series.map((_, si) => {
    const v0 = columns[lo]!.values[si] ?? 0;
    const v1 = columns[hi]!.values[si] ?? 0;
    return colIdx.includes(si) && v0 > 0 && v1 > 0
      ? (v1 / v0) ** (1 / cagrPeriods(columns[lo]!.label, columns[hi]!.label, hi - lo)) - 1
      : null;
  });
}

/** The width of the Series CAGR column right of the last column. */
function cagrColumnW(o: Pick<Opts, "seriesCagr" | "fs">): number {
  const texts = (o.seriesCagr ?? []).flatMap((v) => (v === null ? [] : [fmtSignedPct(v, 0)]));
  return texts.length ? Math.max(...texts.map((t) => textWidth(t, o.fs))) + 8 : 0;
}

/** Totals show by default on a stacked chart; one that repeats its lone segment's label, or a 100% chart whose columns all sum alike, says nothing. */
function totalsShown(state: StackedColumnState, bars: number, totals: number[]): boolean {
  const lay = layoutOf(state);
  const is100 = lay === "100%";
  if (bars === 0 || !(state.showTotals ?? (lay === "stacked" && !state.area))) return false;
  const seg = state.segmentLabels ?? (is100 ? "percent" : "value");
  if (bars === 1 && seg === "value") return false;
  return !(is100 && totals.every((t) => Math.abs(t - totals[0]!) < 1e-9));
}

/** Series labels need a free end: a cluster or a bar chart falls back to a legend on top. */
function legendOf(state: StackedColumnState, noSeries: boolean): Ctx["legendPos"] {
  const pos =
    state.legendPosition ?? (state.series.length < 2 ? "none" : state.area ? "series" : "top");
  return pos === "series" && noSeries ? "top" : pos;
}

/** The chart's settings with think-cell's defaults filled in; series labels suit a column chart that is not clustered. */
function options(state: StackedColumnState): Opts {
  const area = Boolean(state.area);
  const bar = !area && state.orientation === "bar";
  const chartLayout = layoutOf(state);
  const clustered = chartLayout === "clustered";
  const is100 = chartLayout === "100%";
  const columns = orderedColumns(state);
  const colIdx = state.series.flatMap((ser, i) =>
    isLine(ser) || isNet(ser) || isTable(ser) ? [] : [i],
  );
  const lines = state.series.flatMap((ser, i) => (isLine(ser) ? [i] : []));
  const nets = area ? [] : state.series.flatMap((ser, i) => (isNet(ser) ? [i] : []));
  const tables = area || bar ? [] : state.series.flatMap((ser, i) => (isTable(ser) ? [i] : []));
  const legendPos = legendOf(state, clustered || bar);
  const totals = columns.map((c) => sumOf(c.values, colIdx));
  const u2 = state.secondaryUnit ?? {};
  return {
    state,
    fs: fontSizeOf(state),
    series: state.series,
    bar,
    area,
    layout: chartLayout,
    is100,
    clustered,
    columns,
    // think-cell stacks the sheet's first row on top (farthest from the axis); clusters read left to right.
    order: (state.segmentOrder === "reverse") !== clustered ? colIdx : colIdx.reverse(),
    lines,
    nets,
    tables,
    segMode: state.segmentLabels ?? (is100 ? "percent" : area ? "none" : "value"),
    showTotals: !clustered && totalsShown(state, colIdx.length, totals),
    legendPos,
    legendLayout: state.legendLayout ?? (state.series.length >= 4 ? "grid2" : "row"),
    gapWidth: Math.max(25, Math.min(250, state.gapWidth ?? 75)),
    fmt: primaryFormat(state, columns),
    fmt2: (v) => fmtVal(v, u2.prefix ?? "", u2.suffix ?? "", u2.decimals),
    totals,
    // A stack with negatives shows each segment's share of its whole height.
    denoms: columns.map((c, i) =>
      is100 && c.hundred && c.hundred > 0
        ? c.hundred
        : !is100 && !clustered && !area
          ? colIdx.reduce((a, si) => a + Math.abs(c.values[si] ?? 0), 0)
          : totals[i]!,
    ),
    peaks: clustered
      ? columns.map((c) => Math.max(0, ...colIdx.map((si) => c.values[si] ?? 0)))
      : totals,
    captionSide: bar ? "right" : "above",
    seriesCagr: seriesCagrs(state, columns, colIdx),
    onSecondary: (si) =>
      isLine(state.series[si]) &&
      (is100 || (state.series[si]!.axis === "secondary" && state.secondaryAxis !== false)),
  };
}

/** The values a set of series plots, over every category. */
function valuesOf(o: Opts, idx: number[]): number[] {
  return o.columns.flatMap((c) => idx.map((si) => c.values[si] ?? 0));
}

/** How far totals, a cluster's value labels or line point labels reach past the plot's far end. */
function labelReachOf(o: Opts): number {
  const extent = (size: number, vals: number[]) =>
    o.bar ? Math.max(0, ...vals.map((t) => textWidth(o.fmt(t), size))) + 8 : size * 2;
  const labelled = o.lines.filter((si) => (o.series[si]!.labels ?? "none") !== "none");
  const lineReach = labelled.length ? extent(o.fs, valuesOf(o, labelled)) : 0;
  // Totals wider than their slot even when shrunk stagger over two rows.
  const slot = (o.state.widthPt * 0.85) / Math.max(1, o.columns.length);
  const crowded =
    !o.bar && Math.max(0, ...o.peaks.map((t) => textWidth(o.fmt(t), o.fs * 0.7))) > slot - 4;
  if (o.showTotals) return Math.max(lineReach, extent(o.fs, o.peaks) + (crowded ? o.fs * 1.2 : 0));
  return Math.max(lineReach, o.clustered && o.segMode !== "none" ? extent(o.fs, o.peaks) : 0);
}

/** think-cell names a column stack's series left of its first column; lines and areas keep them at their ends. */
const seriesOnLeft = (o: Pick<Opts, "legendPos" | "bar" | "area" | "order" | "lines">) =>
  o.legendPos === "series" && !o.bar && !o.area && o.order.length > 0 && o.lines.length === 0;

/** Slide room beside the plot: category names left of bars, series names and the secondary axis right of columns. */
function gutters(o: Opts, axes: { primary: { min: number; max: number } | null; sec: Ctx["sec"] }) {
  const { state } = o;
  const widest = (texts: string[], size: number, pad: number, min: number, cap: number) =>
    Math.min(state.widthPt * cap, Math.max(min, ...texts.map((t) => textWidth(t, size) + pad)));
  const primary = axes.primary;
  const flip = axisAtEnd(o, axes.sec);
  const primaryGut = primary ? (o.bar ? 16 : tickGutter(primary.min, primary.max, o.fmt, o.fs)) : 0;
  return {
    primary: primaryGut,
    flip,
    cagr: cagrColumnW(o),
    series:
      o.legendPos === "series"
        ? widest(
            state.series.map((s) => s.name),
            o.fs,
            12,
            50,
            0.3,
          )
        : 0,
    category: o.bar
      ? widest(
          o.columns.map((c) => c.label),
          o.fs,
          10,
          30,
          0.4,
        )
      : 0,
    table: o.tables.length
      ? widest(
          o.tables.map((si) => state.series[si]!.name),
          o.fs,
          10,
          30,
          0.3,
        )
      : 0,
    axisStart: flip ? 0 : primaryGut,
    axisEnd: flip
      ? primaryGut
      : axes.sec && !o.bar && !floatsAbove(o)
        ? tickGutter(axes.sec.min, axes.sec.max, o.fmt2, o.fs)
        : 0,
  };
}

/** Whether the primary value axis sits right of a column chart: asked for, and no secondary axis there. */
const axisAtEnd = (o: Pick<Opts, "state" | "bar">, sec: unknown) =>
  o.state.axisSide === "end" && !o.bar && !sec;

/** Room left of the plot: lead series names and data table row names share one column. */
function leftGutter(o: Opts, gut: { series: number; table: number }): number {
  return Math.max(seriesOnLeft(o) ? gut.series : 0, gut.table);
}

/** One data table row's pitch. */
const tableRowH = (fs: number) => fs * 1.3 + 2;

/** The data table's band under the category names. */
function tableHeight(o: Pick<Opts, "tables" | "fs">): number {
  return o.tables.length ? o.tables.length * tableRowH(o.fs) + 4 : 0;
}

/** Each category's bar and primary line ends on the drawn scale, for the arrows' headroom. */
function barEnds(
  o: Opts,
  squash: (v: number) => number,
  fromSec: (v: number) => number,
): number[][] {
  return o.columns.map((c, ci) => {
    const lineEnds = [...o.lines, ...o.nets].map((si) =>
      o.onSecondary(si) ? fromSec(c.values[si] ?? 0) : squash(c.values[si] ?? 0),
    );
    if (o.clustered)
      return [...o.order.map((si) => squash(Math.max(0, c.values[si] ?? 0))), ...lineEnds];
    if (o.is100) return [fillOf(o, ci), ...lineEnds];
    return [squash(o.totals[ci]!), ...lineEnds];
  });
}

/** A 100% chart's lines without their axis sit in the top quarter, clear of the columns. */
const floatsAbove = (o: Opts) =>
  o.state.secondaryAxis === false && o.order.length > 0 && o.lines.some(o.onSecondary);

/** The secondary scale spans its lines' values, from 0 unless one dips below (or a band when floating). */
function secondaryScale(o: Opts): Ctx["sec"] {
  const idx = o.lines.filter(o.onSecondary);
  if (idx.length === 0) return null;
  const vals = valuesOf(o, idx);
  const max = Math.max(...vals);
  if (floatsAbove(o)) {
    const lo = Math.min(...vals);
    const span = max - lo || Math.abs(max) || 1;
    return { min: lo - span * 3, max: max + span * 0.1 };
  }
  const min = Math.min(0, ...vals);
  return { min, max: max > min ? max : min + 1 };
}

function plotMap(bar: boolean, origin: Pt, valLen: number): PointMap {
  return bar
    ? (p) => ({ x: origin.x + (valLen - p.y), y: origin.y + p.x })
    : (p) => ({ x: origin.x + p.x, y: origin.y + p.y });
}

/** Column bands: legend, headroom, plot, category labels, bottom legend. A bar chart turns the plot on its side. */
/** The primary scale's raw range; a chart without columns may start its axis above 0. */
/** think-cell draws a log axis only when no two series add up to a total. */
export function logActive(o: Pick<Opts, "state" | "is100" | "clustered" | "order">): boolean {
  return !!o.state.logScale && !o.is100 && (o.clustered || o.order.length <= 1);
}

/** A log axis begins and ends at powers of ten that bracket the positive values. */
export function logRange(values: number[]): { lo: number; hi: number } {
  const pos = values.filter((v) => v > 0);
  if (pos.length === 0) return { lo: 1, hi: 10 };
  const lo = 10 ** Math.floor(Math.log10(Math.min(...pos)));
  const hi = Math.max(lo * 10, 10 ** Math.ceil(Math.log10(Math.max(...pos))));
  return { lo, hi };
}

function primaryRange(o: Opts) {
  const { state } = o;
  if (logActive(o)) {
    const vals = valuesOf(o, [...o.order, ...o.lines.filter((si) => !o.onSecondary(si))]);
    const { lo, hi } = logRange(vals);
    return { yMin: lo, rawMax: hi, showAxis: state.valueAxis ?? true, log: { lo, hi } };
  }
  const lineVals = valuesOf(o, [...o.lines.filter((si) => !o.onSecondary(si)), ...o.nets]);
  // Stacks reach their deepest negative sum, clusters their lowest bar; lines below 0 extend the axis too.
  const negs = stacksNegatives(o)
    ? negativeDepths(o)
    : o.clustered
      ? o.columns.flatMap((col) => o.order.map((si) => col.values[si] ?? 0))
      : [];
  const low =
    o.order.length === 0
      ? Math.min(state.axisMin ?? 0, ...lineVals)
      : Math.min(0, ...negs, ...lineVals);
  const peak = Math.max(
    low + 0.001,
    ...o.peaks,
    ...lineVals,
    state.valueLine?.value ?? 0,
    state.axisMax ?? 0,
  );
  const ticks = niceTicks(low, peak);
  const step = (ticks[1] ?? peak) - (ticks[0] ?? low) || 1;
  const showAxis = !o.is100 && (state.valueAxis ?? (o.area || o.order.length === 0));
  // Without an axis the plot ends at the deepest stack; an axis ends on a tick.
  const yMin = low < 0 && showAxis ? Math.floor(low / step) * step : low;
  const rawMax = floatsAbove(o) ? peak * 1.45 : peak;
  return { yMin, rawMax, showAxis, log: null };
}

/** Lengths of the category axis and of the room the value axis may use. */
function bands(o: Opts, gut: ReturnType<typeof gutters>) {
  const { state, bar } = o;
  const edge = areaEdges(o, gut);
  const colLen = Math.max(
    40,
    state.widthPt -
      20 -
      gut.series -
      gut.cagr -
      (leftGutter(o, gut) - (seriesOnLeft(o) ? gut.series : 0)) -
      gut.axisStart -
      gut.axisEnd -
      edge.left -
      edge.right,
  );
  const n = o.columns.length;
  const slot = colLen / Math.max(1, o.area ? n - 1 : n);
  const catLines =
    bar || numericCategories(o)
      ? 1
      : Math.min(
          3,
          Math.max(1, ...o.columns.map((col) => wrapLines(col.label, o.fs, slot - catPad(o.fs)))),
        );
  const xLabelH = bar ? 0 : o.fs * (1.2 * catLines + 0.4) + 8 + tableHeight(o);
  const legendH = legendHeight(o, bar ? state.widthPt - gut.category : colLen);
  const topLegendH = o.legendPos === "top" ? legendH : 0;
  const bottomLegendH = o.legendPos === "bottom" ? legendH : 0;
  const catLen = bar
    ? Math.max(
        40,
        state.heightPt - topLegendH - bottomLegendH - 8 - gut.axisStart - valueLineRoom(o),
      )
    : colLen;
  const titleH = !bar && gut.primary > 0 && state.axisTitle ? o.fs * 1.4 : 0;
  const avail = bar
    ? state.widthPt - gut.category - 4
    : state.heightPt - topLegendH - titleH - xLabelH - bottomLegendH;
  return { topLegendH, titleH, xLabelH, catLen, avail, edgeLeft: edge.left, catLines, edge };
}

/** An area chart's end points sit on the plot's edges, so half of the first and last category names needs room outside it. */
function areaEdges(o: Opts, gut: ReturnType<typeof gutters>) {
  const first = o.columns[0]?.label ?? "";
  const last = o.columns[o.columns.length - 1]?.label ?? "";
  if (!o.area || o.columns.length < 2)
    return { left: 0, right: 0, leftBlocked: true, rightBlocked: true };
  // Names and totals at the end points are centred on the plot's edge; half of the widest overhangs.
  const half = (ci: number, name: string) => {
    const total = o.showTotals ? textWidth(o.fmt(o.totals[ci]!), o.fs) : 0;
    return Math.min(48, Math.max(textWidth(name, o.fs), total) / 2 + 3);
  };
  const name = (t: string) => Math.min(40, textWidth(t, o.fs) / 2 + 2);
  // Value labels may not cover an axis or the series names; category names sit below both.
  const leftBlocked = gut.axisStart > 0 || seriesOnLeft(o);
  const rightBlocked = gut.axisEnd > 0 || gut.cagr > 0 || (gut.series > 0 && !seriesOnLeft(o));
  const n = o.columns.length;
  return {
    left: Math.max(0, name(first) - 10 - gut.axisStart, leftBlocked ? 0 : half(0, first) - 8),
    right: Math.max(
      0,
      name(last) - 10 - gut.series - gut.axisEnd,
      rightBlocked ? 0 : half(n - 1, last) - 8,
    ),
    leftBlocked,
    rightBlocked,
  };
}

/** The drawn value scale: 100%, log, or linear with an optional value break. */
function valueScale(
  o: Opts,
  range: ReturnType<typeof primaryRange>,
  s: {
    yMin: number;
    valueBreak: ValueBreak | null | undefined;
    bandPt: number;
    span: number;
  },
) {
  const { rawMax, log } = range;
  const sq = o.is100
    ? NO_SQUASH
    : log
      ? { ...NO_SQUASH, squash: (v: number) => Math.log10(Math.max(v, log.lo)) }
      : breakScale(s.valueBreak, { min: s.yMin, max: rawMax }, s.bandPt, s.span);
  const yMax = o.is100
    ? Math.max(1, ...o.columns.map((_, ci) => fillOf(o, ci)))
    : sq.squash(rawMax);
  const logTicks = log
    ? Array.from(
        { length: Math.round(Math.log10(log.hi / log.lo)) + 1 },
        (_, i) => log.lo * 10 ** i,
      )
    : null;
  return { sq, yMax, logTicks };
}

/** A bar chart's value line names itself above the plot, clear of the rows. */
const valueLineRoom = (o: Opts) =>
  o.bar && o.state.valueLine && o.state.valueLine.label !== "" && !o.is100 ? o.fs * 1.5 : 0;

/** Headroom asks: arrows clear the labelled points and any total lifted over them. */
function plotNeeds(o: Opts, ends: number[][], labelReach: number, ppu: number): Needs {
  const lineNeeds = lineLabelNeeds(o, ends, ppu);
  const reach = ends.map((row) => [...row]);
  for (const n of lineNeeds) reach[n.ci]!.push(n.peak + (n.need - o.fs * 1.5) / ppu);
  const sp = spacing(o.bar, labelReach, o.fs);
  return [...arrowNeeds(o.state, o.columns, reach, sp, o.bar), ...lineNeeds];
}

function layout(state: StackedColumnState, offset: { left: number; top: number }): Ctx {
  const o = options(state);
  const { bar } = o;
  const range = primaryRange(o);
  const { rawMax, showAxis, log } = range;
  let yMin = log ? Math.log10(log.lo) : range.yMin;
  const sec = secondaryScale(o);
  const labelReach = labelReachOf(o);
  const gut = gutters(o, { primary: showAxis ? { min: yMin, max: rawMax } : null, sec });
  const { topLegendH, titleH, xLabelH, catLen, avail, edgeLeft, catLines, edge } = bands(o, gut);
  const n = o.columns.length;
  const slotW = o.area && n > 1 ? catLen / (n - 1) : catLen / Math.max(1, n);
  const nums = numericCategories(o);
  const xNum = nums && { values: nums, min: nums[0]!, max: nums[n - 1]! };
  const xAt = (ci: number) =>
    xNum
      ? slotW / 2 + ((xNum.values[ci]! - xNum.min) / (xNum.max - xNum.min)) * (catLen - slotW)
      : o.area && n > 1
        ? ci * slotW
        : (ci + 0.5) * slotW;
  const barW = o.area ? Math.min(slotW * 0.9, 48) : slotW / (1 + o.gapWidth / 100);
  const unitW = o.clustered ? barW / Math.max(1, o.order.length) : barW;
  const valueBreak = o.area || log ? null : state.valueBreak;
  const bandPt = bandExtent(valueBreak, unitW);
  const { sq, yMax, logTicks } = valueScale(o, range, {
    yMin,
    valueBreak,
    bandPt,
    span: avail * 0.8,
  });
  const fromSec = (v: number) =>
    sec ? yMin + ((v - sec.min) / (sec.max - sec.min)) * (yMax - yMin) : yMin;
  const ends = barEnds(o, sq.squash, fromSec);
  const needs = plotNeeds(o, ends, labelReach, (avail * 0.9) / (yMax - yMin || 1));
  const room = headroom(needs, labelReach > 0 ? labelReach : 4, { min: yMin, max: yMax }, avail);
  const valLen = Math.max(plotFloor(avail), avail - room);
  yMin = negativeLabelFloor(o, { yMin, yMax, valLen, scaled: [valueBreak, log] });
  const yOf = (v: number) => (1 - (v - yMin) / (yMax - yMin || 1)) * valLen;
  const y2Of = (v: number) => (sec ? (1 - (v - sec.min) / (sec.max - sec.min)) * valLen : valLen);
  const lead = leftGutter(o, gut);
  const plotLeft = offset.left + (bar ? gut.category : 10 + lead + gut.axisStart + edgeLeft);
  const plotTop = offset.top + topLegendH + titleH + (bar ? 4 + valueLineRoom(o) : room);
  const map = plotMap(bar, { x: plotLeft, y: plotTop }, valLen);
  const bottomTop = bar ? plotTop + catLen + gut.axisStart + 6 : plotTop + valLen + xLabelH + 4;
  const legendBox =
    o.legendPos === "top" || o.legendPos === "bottom"
      ? {
          left: plotLeft,
          top: o.legendPos === "top" ? offset.top + 2 : bottomTop,
          width: bar ? state.widthPt - gut.category : catLen,
        }
      : null;
  return {
    ...o,
    yMin,
    yMax,
    catLen,
    valLen,
    slotW,
    catLines,
    xAt,
    xNum,
    barW,
    unitW,
    labelReach,
    catGutter: gut.category,
    tableGut: gut.table,
    areaEdge: edge,
    right: offset.left + state.widthPt,
    frameTop: offset.top,
    title: titleH
      ? { top: offset.top + topLegendH, h: titleH, gut: gut.primary, end: gut.flip }
      : null,
    legendBox,
    map,
    yOf,
    squash: sq.squash,
    band: bandAt(valueBreak, sq, unitW, yOf),
    sec,
    showAxis,
    log,
    logTicks,
    yOfSeries: (si, v) => (o.onSecondary(si) ? y2Of(v) : yOf(sq.squash(v))),
    fmtSeries: (si, v) => (o.onSecondary(si) ? o.fmt2(v) : o.fmt(v)),
  };
}

/** The axis floor that leaves a line of room under the deepest negative cluster bar for its label. */
function negativeLabelFloor(
  o: Opts,
  { yMin, yMax, valLen, scaled }: { yMin: number; yMax: number; valLen: number; scaled: unknown[] },
): number {
  if (scaled.some(Boolean) || !o.clustered || o.segMode === "none") return yMin;
  const lows = o.columns.flatMap((col) => o.order.map((si) => col.values[si] ?? 0));
  // A bar's label sits left of its end, so its text width must fit before the category names.
  const reach = (v: number) => (o.bar ? textWidth(o.fmt(v), o.fs) + 8 : o.fs * 1.2 + 3);
  const floors = lows
    .filter((v) => v < 0)
    .map((v) => {
      const k = Math.min(0.5, reach(v) / valLen);
      return (v - k * yMax) / (1 - k);
    });
  return Math.min(yMin, ...floors);
}

/** The primary label format; without set decimals, as many as the most precise cell. */
function primaryFormat(state: StackedColumnState, columns: StackedColumnCategory[]) {
  const decimals = state.decimals ?? dataDecimals(columns.flatMap((c) => c.values));
  return (v: number) => fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", decimals);
}

/** Plain stacked columns stack negatives below 0; the other layouts drop them. */
const stacksNegatives = (o: Pick<Opts, "is100" | "clustered" | "area">) =>
  !o.is100 && !o.clustered && !o.area;

const signedValue = (o: Pick<Opts, "is100" | "clustered" | "area">, v: number | null | undefined) =>
  stacksNegatives(o) || o.clustered ? (v ?? 0) : Math.max(0, v ?? 0);

/** The lowest point of each stack's negative segments. */
const negativeDepths = (o: Opts) =>
  o.columns.map((col) => o.order.reduce((acc, si) => acc + Math.min(0, col.values[si] ?? 0), 0));

/** A segment's height on the drawn scale: Office stacks the squashed heights back into squashed tops. */
function drawnSegment(c: Ctx, values: (number | null)[], si: number): number {
  const raw = signedValue(c, values[si]);
  if (c.clustered) return c.squash(raw);
  // A negative segment stacks down from 0 under the earlier negatives, as Office stacks it.
  const side = (v: number) => (raw < 0 ? Math.min(0, v) : Math.max(0, v));
  const below = c.order
    .slice(0, c.order.indexOf(si))
    .reduce((acc, i) => acc + side(signedValue(c, values[i])), 0);
  return c.squash(below + raw) - c.squash(below);
}

/** How much of a 100% column its stack fills: past 1 when its segments outgrow its 100%= cell. */
function fillOf(o: Pick<Opts, "totals" | "denoms">, ci: number): number {
  const d = o.denoms[ci]!;
  return d > 0 ? o.totals[ci]! / d : 0;
}

/** A 100%= cell turns a native 100% chart into a stacked one over shares, so it keeps think-cell's heights. */
function nativeLayout(c: Ctx): ChartLayout {
  return c.is100 && c.columns.some((col) => col.hundred) ? "stacked" : c.layout;
}

const NATIVE_TYPES = {
  column: { stacked: "ColumnStacked", "100%": "ColumnStacked100", clustered: "ColumnClustered" },
  bar: { stacked: "BarStacked", "100%": "BarStacked100", clustered: "BarClustered" },
  area: { stacked: "AreaStacked", "100%": "AreaStacked100", clustered: "AreaStacked" },
} as const;

/** The value a series puts in the native chart: squashed column segments, raw lines on the secondary axis. */
function nativeValues(c: Ctx, si: number): (number | null)[] {
  const log = c.log;
  if (log && !c.onSecondary(si)) {
    return c.columns.map((col) => {
      const v = col.values[si] ?? null;
      return v === null && isLine(c.series[si]) ? null : Math.max(v ?? 0, log.lo);
    });
  }
  if (!isLine(c.series[si]))
    return c.columns.map((col, ci) =>
      nativeLayout(c) === c.layout
        ? drawnSegment(c, col.values, si)
        : Math.max(0, col.values[si] ?? 0) / (c.denoms[ci] || 1),
    );
  return c.columns.map((col) => {
    const v = col.values[si] ?? null;
    if (v === null) return null;
    return c.onSecondary(si) ? v : c.squash(v);
  });
}

/** A column chart's lines join its native chart; a bar chart's lines (profiles) are drawn as shapes. */
function nativeSeries(c: Ctx): number[] {
  return c.bar ? c.order : [...c.order, ...c.lines];
}

function styleNativeSeries(
  c: Ctx,
  chart: ReturnType<ReturnType<Slide["shapes"]["addChart"]>["getChart"]>,
) {
  const idx = nativeSeries(c);
  chart.series.items.forEach((ser, k) => {
    const spec = c.series[idx[k]!]!;
    if (isLine(spec)) {
      ser.format.line.color = spec.color;
      ser.format.line.weight = 1.75;
      ser.format.line.lineStyle = nativeLineStyle(spec);
      ser.markerStyle = nativeMarker(spec);
      if (spec.marker && spec.marker !== "none") {
        ser.markerSize = 5;
        ser.markerBackgroundColor = spec.color;
        ser.markerForegroundColor = spec.color;
      }
      ser.smooth = Boolean(spec.smooth);
      return;
    }
    ser.format.fill.setSolidColor(spec.color ?? "#64748B");
    if (c.area) {
      ser.format.line.clear();
      return;
    }
    ser.format.line.color = "#FFFFFF";
    ser.format.line.weight = c.clustered ? 0 : 0.75;
    if (c.clustered) ser.format.line.clear();
    ser.gapWidth = c.gapWidth;
    ser.overlap = c.clustered ? 0 : 100;
  });
}

/** A line-only chart's categories as ascending numbers, or null when any is not one. */
export function numericCategories(o: {
  bar: boolean;
  order: number[];
  columns: { label: string }[];
}): number[] | null {
  if (o.bar || o.order.length > 0 || o.columns.length < 2) return null;
  const xs = o.columns.map((c) => (/^\s*-?\d+(\.\d+)?\s*$/.test(c.label) ? Number(c.label) : NaN));
  return xs.every((x, i) => Number.isFinite(x) && (i === 0 || x > xs[i - 1]!)) ? xs : null;
}

/** Hides an axis and pins its range to the overlay's scale. */
function pinAxis(
  axis: {
    visible: boolean;
    minimum?: number;
    maximum?: number;
    majorGridlines: { visible: boolean };
  },
  min: number,
  max: number,
) {
  axis.minimum = min;
  axis.maximum = max;
  axis.visible = false;
  axis.majorGridlines.visible = false;
}

/** The bars and lines as a native c:chart (editable OOXML chart and embedded xlsx), its plot pinned to the overlay's box. */
function addNativeChart(slide: Slide, c: Ctx): void {
  const idx = nativeSeries(c);
  if (idx.length === 0) return;
  const plot = boxOf(c, 0, 0, c.catLen, c.valLen);
  const chartShape = slide.shapes.addChart({
    type: c.order.length
      ? NATIVE_TYPES[c.area ? "area" : c.bar ? "bar" : "column"][nativeLayout(c)]
      : c.xNum
        ? "XYScatterLines"
        : "Line",
    ...(c.xNum ? {} : { categories: c.columns.map((col) => col.label) }),
    series: idx.map((si) => ({
      name: c.series[si]!.name,
      values: nativeValues(c, si),
      ...(c.xNum ? { xValues: c.xNum.values } : {}),
      ...(isLine(c.series[si]) && c.order.length ? { chartType: "Line" as const } : {}),
      ...(c.onSecondary(si) && !c.bar ? { axisGroup: "Secondary" as const } : {}),
    })),
    legendPosition: "none",
    left: plot.left - CHART_INSET,
    top: plot.top - CHART_INSET,
    width: plot.width + CHART_INSET * 2,
    height: plot.height + CHART_INSET * 2,
  });
  const chart = chartShape.getChart();
  chart.displayBlanksAs = c.state.interpolate ? "Interplotted" : "NotPlotted";
  chart.format.fill.clear();
  chart.format.border.clear();
  chart.plotArea.format.fill.clear();
  chart.plotArea.format.border.clear();
  chart.plotArea.set({
    insideLeft: 0,
    insideTop: 0,
    insideWidth: plot.width,
    insideHeight: plot.height,
  });
  const { valueAxis, categoryAxis } = chart.axes;
  if (c.log) {
    valueAxis.scaleType = "Logarithmic";
    valueAxis.logBase = 10;
    pinAxis(valueAxis, c.log.lo, c.log.hi);
  } else pinAxis(valueAxis, c.yMin, c.yMax);
  if (c.xNum) {
    const pad = ((c.xNum.max - c.xNum.min) * (c.slotW / 2)) / (c.catLen - c.slotW);
    pinAxis(categoryAxis, c.xNum.min - pad, c.xNum.max + pad);
  }
  categoryAxis.visible = false;
  if (!c.xNum) categoryAxis.isBetweenCategories = !c.area;
  if (c.bar) categoryAxis.reversePlotOrder = true;
  if (c.sec && !c.bar) {
    pinAxis(chart.axes.getItem("Value", "Secondary"), c.sec.min, c.sec.max);
    chart.axes.getItem("Category", "Secondary").visible = false;
  }
  styleNativeSeries(c, chart);
}

/** The category axis line, at 0 when the value axis starts below it. */
function drawBaseline(slide: Slide, c: Ctx): void {
  const y = c.yMin < 0 ? c.yOf(0) : c.valLen;
  const base = addSegment(slide, c.map({ x: 0, y }), c.map({ x: c.catLen, y }));
  base.lineFormat.color = INK;
  base.lineFormat.weight = 0.9;
}

function segmentText(
  c: Pick<Opts, "segMode" | "fmt">,
  raw: number,
  total: number,
  stacked2: boolean,
): string {
  const pct = `${total > 0 ? Math.round((raw / total) * 100) : 0}%`;
  if (c.segMode === "percent") return pct;
  if (c.segMode === "value") return c.fmt(raw);
  return stacked2 ? `${c.fmt(raw)}\r(${pct})` : pct;
}

/** One size for an area's labels, small enough that an end label and its neighbour fit one slot. */
function areaLabelSize(c: Ctx): number {
  if (c.areaFs) return c.areaFs;
  const widest = Math.max(
    1,
    ...c.columns.flatMap((col, ci) =>
      col.values.map((v) => textWidth(segmentText(c, v ?? 0, c.denoms[ci]!, false), c.fs)),
    ),
  );
  // The end label sits half its width in from the edge, so two labels share 1.5 widths.
  const k = (c.slotW / 1.5 - 6) / widest;
  return (c.areaFs = Math.max(shrinkFloor(c.fs), c.fs * Math.min(1, k)));
}

/** An area series' upper and lower edges at plot position x, straight between category points. */
function areaEdgesAt(c: Ctx, si: number, x: number): { top: number; bot: number } {
  const spans = (c.areaSpans ??= c.columns.map((col, ci) => {
    const m: Record<number, { yTop: number; yBot: number }> = {};
    for (const s of stackSpans(c, col, c.denoms[ci]!)) m[s.si] = s;
    return m;
  }));
  const n = c.columns.length;
  let i = 0;
  while (i < n - 2 && x > c.xAt(i + 1)) i++;
  const a = spans[i]![si]!;
  const b = spans[Math.min(n - 1, i + 1)]![si]!;
  const x0 = c.xAt(i);
  const x1 = c.xAt(Math.min(n - 1, i + 1));
  const t = x1 > x0 ? Math.max(0, Math.min(1, (x - x0) / (x1 - x0))) : 0;
  return { top: a.yTop + (b.yTop - a.yTop) * t, bot: a.yBot + (b.yBot - a.yBot) * t };
}

/** The part of an area's band that is filled across the whole of [l, r]. */
function areaBandOver(c: Ctx, si: number, l: number, r: number): { top: number; bot: number } {
  const xs = [l, r, ...c.columns.map((_, ci) => c.xAt(ci)).filter((x) => x > l && x < r)];
  let top = -Infinity,
    bot = Infinity;
  for (const x of xs) {
    const e = areaEdgesAt(c, si, x);
    top = Math.max(top, e.top);
    bot = Math.min(bot, e.bot);
  }
  return { top, bot };
}

/** An area label sits where its band is filled under all of its ink, or is left out. */
function drawAreaLabel(
  slide: Slide,
  c: Ctx,
  mid: number,
  seg: { raw: number; total: number; si: number; color: string },
): void {
  const placed = (c.segInk ??= []);
  const base = areaLabelSize(c);
  const color = isDark(seg.color) ? "#FFFFFF" : "#000000";
  const texts = [true, false].map((two) => segmentText(c, seg.raw, seg.total, two));
  for (const size of [base, Math.max(Math.min(base, 6), base * 0.85)]) {
    for (const text of new Set(texts)) {
      const lines = text.split("\r");
      const w = Math.max(...lines.map((l) => textWidth(l, size))) + 4;
      const h = lines.length * (size + 2);
      if (w > c.catLen) continue;
      const l = Math.max(0, Math.min(c.catLen - w, mid - w / 2));
      const band = areaBandOver(c, seg.si, l, l + w);
      if (band.bot - band.top < h + 2) continue;
      const cy = (band.top + band.bot) / 2;
      const ink = boxOf(c, l, cy - h / 2, l + w, cy + h / 2);
      if (placed.some((b) => boxesMeet(b, ink))) continue;
      placed.push(ink);
      addLabel(slide, text, ink, { size, color, wrap: false });
      return;
    }
  }
}

/** A segment label; a segment too small for it gets a tight label stamped in its own fill. */
/** One size for a stack's labels: when any value overruns its column's width, every label shrinks. */
function stackLabelSize(c: Ctx): number {
  if (c.stackFs) return c.stackFs;
  const texts = c.columns.flatMap((col, ci) =>
    c.order.map((si) => segmentText(c, col.values[si] ?? 0, c.denoms[ci]!, false)),
  );
  const wide = texts.some((t) => textWidth(t, c.fs) + 4 > c.barW);
  return (c.stackFs = wide ? Math.max(Math.min(c.fs, 6), c.fs * 0.85) : c.fs);
}

function drawSegmentLabel(
  slide: Slide,
  c: Ctx,
  x: number,
  seg: { raw: number; total: number; si: number; yTop: number; yBot: number; color: string },
): void {
  const len = seg.yBot - seg.yTop;
  if (seg.raw === 0 || (seg.raw < 0 && !stacksNegatives(c)) || c.segMode === "none" || len < 4)
    return;
  if (c.area) return drawAreaLabel(slide, c, x + c.barW / 2, seg);
  // An area's end labels keep their box inside the plot, centred where the label sits.
  const mid = x + c.barW / 2;
  // An area's segment labels stay on its fill, inside the plot.
  const half = c.area ? Math.min(c.barW / 2, mid, c.catLen - mid) : c.barW / 2;
  const box = boxOf(c, mid - half, seg.yTop, mid + half, seg.yBot);
  const text = segmentText(
    c,
    seg.raw,
    seg.total,
    box.height >= c.fs * 2.7 && box.width >= c.fs * 3.8,
  );
  const lines = text.split("\r");
  const fits = (size: number) =>
    box.height >= lines.length * size * 1.2 &&
    box.width >= Math.max(...lines.map((l) => textWidth(l, size))) + 4;
  const placed = (c.segInk ??= []);
  const cx = box.left + box.width / 2;
  const cy = box.top + box.height / 2;
  const inkOf = (size: number) => {
    const w = Math.max(...lines.map((l) => textWidth(l, size))) + 4;
    // Cap height to descender: a one-line label fits a segment a little shorter than its line.
    const h = lines.length * size * 1.2 - size * 0.4 + 2;
    return { left: cx - w / 2, top: cy - h / 2, width: w, height: h };
  };
  // Area labels sit closer than a slot apart; one that meets a neighbour shrinks, then hides.
  const clear = (size: number) => !c.area || !placed.some((b) => boxesMeet(b, inkOf(size)));
  const base = c.area ? areaLabelSize(c) : stackLabelSize(c);
  const fontSize = fits(base) && clear(base) ? base : Math.max(Math.min(base, 6), base * 0.85);
  if (c.area && !clear(fontSize)) return noteDropped(text, inkOf(fontSize), "area label crowded");
  const { width: needW, height: needH } = inkOf(fontSize);
  const color = isDark(seg.color) ? "#FFFFFF" : "#000000";
  if (box.width >= needW && box.height >= needH) {
    const at = (seg.yTop + seg.yBot) / 2;
    const p0 = c.map({ x: mid, y: at });
    const dodge = netDodge(c, mid, seg, c.bar ? needW : needH);
    // A net line through a segment too thin to step around it hides the label.
    if (dodge === null) return noteDropped(text, inkOf(fontSize), "net line through segment");
    const p1 = c.map({ x: mid, y: at + dodge });
    const [ox, oy] = [p1.x - p0.x, p1.y - p0.y];
    placed.push({
      left: cx + ox - needW / 2,
      top: cy + oy - needH / 2,
      width: needW,
      height: needH,
    });
    addLabel(
      slide,
      text,
      { left: box.left + 1 + ox, top: box.top + oy, width: box.width - 2, height: box.height },
      {
        size: fontSize,
        color,
        wrap: false,
      },
    );
    return;
  }
  drawStampedLabel(slide, c, seg, box, color);
}

/** Column-space offset that moves a segment label off any net line through its segment, if one fits. */
function netDodge(
  c: Ctx,
  mid: number,
  seg: { yTop: number; yBot: number },
  ext: number,
): number | null {
  const levels = netLevels(
    c,
    c.columns.findIndex((_, i) => Math.abs(c.xAt(i) - mid) < c.slotW / 2),
  );
  const [lo, hi] = [Math.min(seg.yTop, seg.yBot), Math.max(seg.yTop, seg.yBot)];
  const at = (lo + hi) / 2;
  const meets = (y: number) => levels.some((l) => Math.abs(l - y) < ext / 2 + 1.5);
  // The ink box is padded, so a line just inside its edge still clears the glyphs.
  if (!levels.some((l) => Math.abs(l - at) < ext / 2)) return 0;
  const spots = levels
    .flatMap((l) => [l - ext / 2 - 2, l + ext / 2 + 2])
    .filter((y) => y - ext / 2 >= lo && y + ext / 2 <= hi && !meets(y))
    .sort((a, b) => Math.abs(a - at) - Math.abs(b - at));
  return spots.length ? spots[0]! - at : null;
}

/** A label too big for its segment, stamped small in the segment's own fill when that stays clear. */
function drawStampedLabel(
  slide: Slide,
  c: Ctx,
  seg: { raw: number; total: number; color: string },
  box: Rect,
  color: string,
): void {
  const placed = (c.segInk ??= []);
  const cx = box.left + box.width / 2;
  const cy = box.top + box.height / 2;
  const tight = segmentText(c, seg.raw, seg.total, false);
  const small = Math.max(Math.min(c.fs, 6), c.fs * 0.85);
  const w = Math.max(18, textWidth(tight, small) + 6);
  const h = small * 1.4;
  // A stamped label may overhang its segment a little, never cover the next one's label.
  const at = { left: cx - w / 2, top: cy - h / 2, width: w, height: h };
  if (c.bar ? box.width < w || box.height < h : box.width < 18 || box.height < h - 6)
    return noteDropped(tight, at, "segment too small", seg.color);
  // A net line through the segment's middle moves the stamp along the segment, inside it.
  const room = c.bar ? 0 : Math.max(0, (box.height - h) / 2);
  const offsets = [0, ...[1, 2, 3, 4].flatMap((k) => [(-k * room) / 4, (k * room) / 4])];
  const inkAt = (dy: number) => ({ left: cx - w / 2, top: cy - h / 2 + dy, width: w, height: h });
  const dy = netCrosses(c, inkAt(0))
    ? offsets.find((d) => !netCrosses(c, inkAt(d)) && !placed.some((b) => boxesMeet(b, inkAt(d))))
    : 0;
  const ink = inkAt(dy ?? 0);
  if (placed.some((b) => boxesMeet(b, ink)))
    return noteDropped(tight, ink, "stamp meets a label", seg.color);
  if (netCrosses(c, ink)) return noteDropped(tight, ink, "net line through stamp", seg.color);
  placed.push(ink);
  const tb = addLabel(slide, tight, ink, { size: small, color });
  tb.fill.setSolidColor(seg.color);
}

/** Whether a net line, a level or a join, runs through a slide box. */
function netCrosses(c: Ctx, ink: Rect): boolean {
  if (!c.nets.length) return false;
  const bars = c.columns.map((_, ci) => ({ x: c.xAt(ci) - c.barW / 2, w: c.barW }));
  return netSegments(c, bars).some(({ seg }) => segmentMeets(seg[0], seg[1], ink));
}

/** The frame's horizontal extent in plot coordinates, a hairline inside its edges. */
function frameSpan(c: Ctx): { lo: number; hi: number } {
  const x0 = c.map({ x: 0, y: 0 }).x;
  return { lo: c.right - c.state.widthPt + 2 - x0, hi: c.right - 2 - x0 };
}

/** Where an area's value labels may reach: past the plot's ends unless an axis or series names sit there. */
function labelSpan(c: Ctx): { lo: number; hi: number } {
  const f = frameSpan(c);
  return {
    lo: c.areaEdge.leftBlocked ? 0 : f.lo,
    hi: c.areaEdge.rightBlocked ? c.catLen : f.hi,
  };
}

/** A label past the end of a bar: above a column, right of a bar. */
function addEndLabel(
  slide: Slide,
  c: Ctx,
  end: Pt,
  text: string,
  opts: { size: number; bold: boolean; dodge?: boolean },
) {
  const p = { ...c.map(end) };
  const tw = textWidth(text, opts.size);
  const placed = (c.segInk ??= []);
  const inkAt = (y: number) => ({
    left: p.x - tw / 2,
    top: y - opts.size * 1.2 - 2,
    width: tw,
    height: opts.size * 1.2,
  });
  // A total that would run into a label already placed rises above it.
  for (
    let n = 0, b = opts.dodge && !c.bar && placed.find((q) => boxesMeet(q, inkAt(p.y)));
    b && n < 6;
    n++
  ) {
    if (inkAt(b.top - 1).top < c.frameTop) break;
    p.y = b.top - 1;
    b = placed.find((q) => boxesMeet(q, inkAt(p.y)));
  }
  // With no room left above, a crowded total hides, as think-cell drops labels that overlap.
  if (opts.dodge && !c.bar && placed.some((q) => boxesMeet(q, inkAt(p.y), 2)))
    return noteDropped(text, inkAt(p.y), "total crowded");
  placed.push(
    c.bar
      ? { left: p.x + 5, top: p.y - opts.size * 0.6, width: tw, height: opts.size * 1.2 }
      : inkAt(p.y),
  );
  if (c.bar) {
    const w = tw + 8;
    return addLabel(
      slide,
      text,
      { left: p.x + 3, top: p.y - opts.size * 0.85, width: w, height: opts.size * 1.7 },
      {
        ...opts,
        color: "#000000",
        align: "Left",
      },
    );
  }
  const w = Math.max(c.unitW, tw + 8);
  // A label at the frame's edge slides in rather than hang outside it.
  const left = Math.max(c.right - c.state.widthPt, Math.min(c.right - w, p.x - w / 2));
  return addLabel(
    slide,
    text,
    { left, top: p.y - opts.size * 1.7 - 2, width: w, height: opts.size * 1.7 },
    {
      ...opts,
      color: "#000000",
      valign: "Bottom",
    },
  );
}

function addBarCategoryLabel(slide: Slide, c: Ctx, cx: number, text: string) {
  const p = c.map({ x: cx, y: c.valLen });
  const h = Math.max(c.fs * 1.6, c.slotW);
  addLabel(
    slide,
    text,
    { left: p.x - c.catGutter, top: p.y - h / 2, width: c.catGutter - 4, height: h },
    { size: c.fs, color: INK, align: "Right" },
  );
}

/** A column name's span; an area's end name reaches past the plot into the frame, up to its neighbour's. */
function categorySpan(c: Ctx, cx: number, text: string): { from: number; half: number } {
  const fit = textWidth(text, c.fs) + catPad(c.fs);
  if (c.xNum) return { from: cx - fit / 2, half: fit / 2 };
  if (!c.area) return { from: cx - c.slotW / 2, half: c.slotW / 2 };
  const edge = cx < 1 || cx > c.catLen - 1;
  if (!edge) return { from: cx - Math.min(c.slotW, fit) / 2, half: Math.min(c.slotW, fit) / 2 };
  const next = c.columns[cx < 1 ? 1 : c.columns.length - 2]?.label ?? "";
  const nextFit = Math.min(c.slotW, textWidth(next, c.fs) + catPad(c.fs));
  const { lo, hi } = frameSpan(c);
  if (cx < 1) {
    const inner = cx + c.slotW - nextFit / 2 - 2;
    const half = Math.min(inner - lo, fit) / 2;
    return { from: Math.min(inner - half * 2, Math.max(lo, cx - half)), half };
  }
  const inner = cx - c.slotW + nextFit / 2 + 2;
  const half = Math.min(hi - inner, fit) / 2;
  return { from: Math.max(inner, Math.min(hi - half * 2, cx - half)), half };
}

/** Room between neighbouring category names, so they never read as one. */
const catPad = (fs: number) => Math.max(4, fs * 0.4);

function categoryFontSize(c: Ctx): number {
  const stride = categoryStride(c);
  const sizes = c.columns.map((col, ci) => {
    if (ci % stride !== 0) return c.fs;
    const { half } = categorySpan(c, c.xAt(ci), col.label);
    const word = Math.max(...col.label.split(/\s+/).map((w) => textWidth(w, c.fs)));
    return Math.min(c.fs, (c.fs * (half * 2 - catPad(c.fs))) / word);
  });
  return Math.max(shrinkFloor(c.fs, 0.6), Math.min(...sizes));
}

/** Half the ink width of a category name at the size its slot allows. */
function catInkHalf(c: Ctx, text: string, slot: number): number {
  const word = Math.max(...text.split(/\s+/).map((w) => textWidth(w, c.fs)));
  const size = Math.max(
    shrinkFloor(c.fs, 0.6),
    Math.min(c.fs, (c.fs * (slot - catPad(c.fs))) / word),
  );
  return (word * size) / c.fs / 2;
}

/** Crowded names thin to every k-th, evenly, as think-cell thins its axis labels. */
function categoryStride(c: Ctx): number {
  if (c.catStride !== undefined) return c.catStride;
  const inks = c.columns.map((col) => catInkHalf(c, col.label, c.slotW));
  const clear = (k: number) =>
    inks.every((a, i) => i + k >= inks.length || k * c.slotW >= a + inks[i + k]! + 2);
  let k = 1;
  while (k < inks.length && !clear(k)) k++;
  return (c.catStride = k);
}

/** The size of a column name: one for all names, or an area's own; a year axis keeps the font. */
function categoryLabelSize(c: Ctx, half: number, word: number): number {
  if (c.xNum) return c.fs;
  // An area's end names have their own room past the plot, so each fits on its own.
  if (c.area)
    return Math.max(
      shrinkFloor(c.fs, 0.6),
      Math.min(c.fs, (c.fs * (half * 2 - catPad(c.fs))) / word),
    );
  return (c.catFs ??= categoryFontSize(c));
}

function addCategoryLabel(slide: Slide, c: Ctx, cx: number, text: string, ci: number) {
  if (c.bar) return addBarCategoryLabel(slide, c, cx, text);
  if (!c.xNum && ci % categoryStride(c) !== 0) return;
  const { from, half } = categorySpan(c, cx, text);
  // A word wider than its slot shrinks every name rather than run into the next one.
  const word = Math.max(...text.split(/\s+/).map((w) => textWidth(w, c.fs)));
  const size = categoryLabelSize(c, half, word);
  // The box keeps a gap to its neighbours, so a name that crowds them wraps; never so much that a word breaks inside the 1pt margins.
  const pad = c.xNum
    ? 0
    : Math.max(0, Math.min(catPad(c.fs) / 2 - 0.5, (half * 2 - (word * size) / c.fs - 3) / 2));
  const box = boxOf(
    c,
    from + pad,
    c.valLen + 3,
    from + half * 2 - pad,
    c.valLen + 5 + c.fs * (1.2 * c.catLines + 0.4),
  );
  // Years spaced by value can crowd; a label that would overlap the last one is dropped.
  const ink = textWidth(text, c.fs) / 2;
  if (c.xNum && cx - ink < (c.lastLabelRight ?? -Infinity))
    return noteDropped(text, box, "year crowded");
  if (c.xNum) c.lastLabelRight = cx + ink + 3;
  if (!c.xNum) {
    // Names that still crowd at the smallest size skip, as think-cell thins its axis labels.
    const ink = (word * size) / c.fs / 2;
    const mid = from + half;
    if (mid - ink < (c.lastLabelRight ?? -Infinity))
      return noteDropped(
        text,
        { ...box, left: box.left + box.width / 2 - ink, width: ink * 2 },
        "category crowded",
      );
    c.lastLabelRight = mid + ink + 2;
  }
  addLabel(slide, text, box, { size, color: INK, valign: "Top" });
}

/** think-cell's chart data table: each table series is a row of values under its category's name. */
function drawDataTable(slide: Slide, c: Ctx): void {
  if (!c.tables.length) return;
  const rowH = tableRowH(c.fs);
  const top = c.valLen + 5 + c.fs * (1.2 * c.catLines + 0.4) + 4;
  const rule = addSegment(slide, c.map({ x: -c.tableGut, y: top }), c.map({ x: c.catLen, y: top }));
  rule.lineFormat.color = "#A6A6A6";
  rule.lineFormat.weight = 0.5;
  c.tables.forEach((si, r) => {
    const y = top + 2 + r * rowH;
    const name = c.series[si]!.name;
    const nameBox = boxOf(c, -c.tableGut, y, -4, y + rowH);
    const size = fitText(name, c.fs, nameBox.width, rowH);
    addLabel(slide, name, nameBox, { size, color: INK, align: "Right", valign: "Middle" });
    c.columns.forEach((col, ci) => {
      const v = col.values[si];
      if (v === null || v === undefined) return;
      const u = c.series[si]!.unit;
      const text = u ? fmtVal(v, u.prefix ?? "", u.suffix ?? "", u.decimals) : c.fmt(v);
      const x = c.xAt(ci);
      const box = boxOf(c, x - c.slotW / 2 + 1, y, x + c.slotW / 2 - 1, y + rowH);
      const fit = fitText(text, c.fs, box.width, rowH);
      addLabel(slide, text, box, { size: fit, color: INK, align: "Center", valign: "Middle" });
    });
  });
}

/** Cuts each bar that spans the break with the band. */
function drawValueBreaks(slide: Slide, c: Ctx, bars: BarGeom[]): void {
  const band = c.band;
  if (!band) return;
  for (const g of bars) {
    if (c.clustered) {
      g.units.forEach((u) => {
        if (u.topY <= band.top) drawBreakBand(slide, band, u.cx - c.unitW / 2, c.unitW, c.map);
      });
    } else if (g.topY <= band.top) {
      drawBreakBand(slide, band, g.x, c.barW, c.map);
    }
  }
}

function drawCategoryBreaks(slide: Slide, c: Ctx): void {
  for (const label of c.state.categoryBreaks ?? []) {
    const ci = c.columns.findIndex((col) => col.label === label);
    if (ci > 0) drawCategoryBreak(slide, (c.xAt(ci - 1) + c.xAt(ci)) / 2, c.valLen, INK, c.map);
  }
}

/** A stack's segments on the drawn scale, from the baseline out. */
function stackSpans(c: Ctx, col: StackedColumnCategory, total: number) {
  let cum = 0;
  let depth = 0;
  return c.order.map((si) => {
    const raw = signedValue(c, col.values[si]);
    if (raw < 0) {
      const yTop = c.yOf(c.squash(depth));
      depth += raw;
      return { si, raw, yBot: c.yOf(c.squash(depth)), yTop };
    }
    const yBot = c.yOf(c.squash(cum));
    cum += c.is100 ? (total > 0 ? raw / total : 0) : raw;
    return { si, raw, yBot, yTop: c.yOf(c.squash(cum)) };
  });
}

function drawStack(
  slide: Slide,
  c: Ctx,
  col: StackedColumnCategory,
  total: number,
  x: number,
): number[] {
  const segTops: number[] = new Array(c.state.series.length).fill(c.valLen);
  for (const { si, raw, yBot, yTop } of stackSpans(c, col, total)) {
    segTops[si] = yTop;
    const color = c.state.series[si]?.color ?? "#64748B";
    const [p, q] = [c.map({ x, y: yTop }), c.map({ x: x + c.barW, y: yBot })];
    const rect = { left: Math.min(p.x, q.x), top: Math.min(p.y, q.y) };
    const size = { width: Math.abs(p.x - q.x), height: Math.abs(p.y - q.y) };
    (c.fills ??= []).push({ rect: { ...rect, ...size }, color });
    drawSegmentLabel(slide, c, x, { raw, total, si, ...clearOfBand(c.band, yTop, yBot), color });
  }
  return segTops;
}

function drawCluster(
  slide: Slide,
  c: Ctx,
  col: StackedColumnCategory,
  x: number,
): BarGeom["units"] {
  const units: BarGeom["units"] = new Array(c.state.series.length);
  // A negative bar hangs from the baseline, so its top is the baseline.
  const tops = c.order.map((si) => c.yOf(c.squash(Math.max(0, col.values[si] ?? 0))));
  const placed = (c.clusterInks ??= []);
  c.order.forEach((si, k) => {
    const value = col.values[si] ?? 0;
    const cx = x + (k + 0.5) * c.unitW;
    const topY = tops[k]!;
    units[si] = { cx, topY, value };
    if (c.segMode === "none" || value === 0) return;
    if (value < 0)
      return addNegativeEndLabel(slide, c, { x: cx, y: c.yOf(c.squash(value)) }, c.fmt(value));
    const text = c.fmt(value);
    const { size, y, dx } = clusterLabelSpot(c, text, { tops, k, cx, placed, right: c.catLen });
    const w = textWidth(text, size);
    placed.push({ left: cx + dx - w / 2, right: cx + dx + w / 2, top: y - size * 1.2, bottom: y });
    addEndLabel(slide, c, { x: cx + dx, y }, text, { size, bold: false });
  });
  return units;
}

/** A negative bar's value label sits past its end: below a column, left of a bar. */
function addNegativeEndLabel(slide: Slide, c: Ctx, end: Pt, text: string): void {
  const size = Math.max(
    c.fs * 0.85,
    Math.min(c.fs, ((c.unitW + 2) * c.fs) / textWidth(text, c.fs)),
  );
  const p = c.map(end);
  const tw = textWidth(text, size);
  const h = size * 1.2;
  const ink = c.bar
    ? { left: p.x - 5 - tw, top: p.y - h / 2, width: tw, height: h }
    : { left: p.x - tw / 2, top: p.y + 2, width: tw, height: h };
  (c.segInk ??= []).push(ink);
  const box = c.bar
    ? { left: p.x - 3 - (tw + 8), top: p.y - size * 0.85, width: tw + 8, height: size * 1.7 }
    : { left: p.x - (tw + 8) / 2, top: p.y + 1, width: tw + 8, height: h + 2 };
  addLabel(slide, text, box, {
    size,
    color: "#000000",
    align: c.bar ? "Right" : "Center",
    valign: "Top",
  });
}

type LabelInk = { left: number; right: number; top: number; bottom: number };

/**
 * A cluster label shrinks toward its bar's width; one that still overhangs a taller neighbour
 * slides toward the lower side, and climbs only when both neighbours (or the last label) block it.
 */
export function clusterLabelSpot(
  c: Pick<Ctx, "unitW" | "fs">,
  text: string,
  at: { tops: number[]; k: number; cx?: number; placed?: LabelInk[]; right?: number },
): { size: number; y: number; dx: number } {
  const fit = ((c.unitW + 2) * c.fs) / Math.max(1, textWidth(text, c.fs));
  const size = Math.max(c.fs * 0.85, Math.min(c.fs, fit));
  const w = textWidth(text, size);
  const topY = at.tops[at.k]!;
  const taller = (t: number | undefined) => t !== undefined && t < topY - 1;
  const lt = taller(at.tops[at.k - 1]);
  const rt = taller(at.tops[at.k + 1]);
  // A label as wide as its bar slides until its ink clears the taller neighbour by 1.5pt.
  const over = w > c.unitW - 3 ? (w - c.unitW) / 2 + 1.5 : 0;
  let dx = 0;
  let y = topY;
  if (over > 0 && lt && rt) y = Math.min(at.tops[at.k - 1]!, at.tops[at.k + 1]!) - 2;
  else if (over > 0 && lt) dx = over;
  else if (over > 0 && rt) dx = -over;
  const cx = at.cx ?? 0;
  // The label stays inside the plot's width, as addEndLabel would clamp it.
  dx = Math.max(w / 2 - cx, Math.min((at.right ?? Infinity) - w / 2 - cx, dx));
  const h = size * 1.2;
  for (let guard = 0; guard < 8; guard++) {
    const hit = (at.placed ?? []).find(
      (p) =>
        cx + dx - w / 2 < p.right + 2 &&
        cx + dx + w / 2 > p.left - 2 &&
        y - h < p.bottom &&
        y > p.top,
    );
    if (!hit) break;
    const push = hit.right + 2 - (cx + dx - w / 2);
    // Slide right past an earlier label while that keeps clear of a taller right neighbour.
    if (!rt && dx + push <= over + w / 2 && cx + dx + push + w / 2 <= (at.right ?? Infinity))
      dx += push;
    else y = hit.top - 1;
  }
  return { size, y, dx };
}

/** Managed think-cell labels: segment shares or values, totals and category names. */
function drawBars(slide: Slide, c: Ctx): BarGeom[] {
  return c.columns.map((col, ci) => {
    const total = c.totals[ci]!;
    const denom = c.denoms[ci]!;
    const cx = c.xAt(ci);
    // An area's end labels move in just far enough to stay inside the frame.
    const widest = Math.max(
      0,
      ...(c.segMode === "none"
        ? []
        : col.values.map((v) => textWidth(segmentText(c, v ?? 0, denom, false), c.fs))),
    );
    const inset = Math.min(c.barW, widest + 4) / 2;
    const span = labelSpan(c);
    const x = c.area
      ? Math.max(inset, Math.min(c.catLen - inset, cx)) - c.barW / 2
      : cx - c.barW / 2;
    const topY = c.yOf(c.is100 ? fillOf(c, ci) : c.squash(total));
    const segTops = c.clustered ? [] : drawStack(slide, c, col, denom, x);
    const units = c.clustered ? drawCluster(slide, c, col, x) : [];
    // A stack with negatives totals to its net sum, still labelled above its top.
    const text = c.fmt(
      stacksNegatives(c) ? c.order.reduce((a, si) => a + (col.values[si] ?? 0), 0) : total,
    );
    // A total wider than its slot shrinks so it never runs into the next one.
    const size = Math.max(
      shrinkFloor(c.fs),
      Math.min(c.fs, (c.fs * (c.slotW - 4)) / textWidth(text, c.fs)),
    );
    const half = textWidth(text, size) / 2;
    const totalX = c.area ? Math.max(span.lo + half, Math.min(span.hi - half, cx)) : cx;
    const labelY = c.area
      ? Math.min(topY, areaTopOver(c, totalX - half - 2, totalX + half + 2) - 2)
      : topY;
    if (c.showTotals && total > 0)
      addEndLabel(slide, c, { x: totalX, y: clearOfLines(c, col, labelY, half + 2) }, text, {
        size: c.bar ? c.fs : size,
        bold: false,
        dodge: true,
      });
    addCategoryLabel(slide, c, cx, col.label, ci);
    return { idx: ci, label: col.label, cx, x, w: c.barW, total, topY, segTops, units };
  });
}

/** The highest point of an area chart's top edge between x0 and x1. */
function areaTopOver(c: Ctx, x0: number, x1: number): number {
  const pts = c.columns.map((_, k) => ({
    x: c.xAt(k),
    y: c.yOf(c.is100 ? fillOf(c, k) : c.squash(c.totals[k]!)),
  }));
  let top = Infinity;
  pts.forEach((p, k) => {
    if (p.x >= x0 && p.x <= x1) top = Math.min(top, p.y);
    const q = pts[k + 1];
    if (!q || q.x === p.x) return;
    for (const x of [x0, x1])
      if (x > Math.min(p.x, q.x) && x < Math.max(p.x, q.x))
        top = Math.min(top, p.y + ((q.y - p.y) * (x - p.x)) / (q.x - p.x));
  });
  return top;
}

/** Column-space levels of the net lines at a category. */
function netLevels(c: Ctx, ci: number): number[] {
  return (c.nets ?? []).flatMap((si) => {
    const v = c.columns[ci]?.values[si];
    return v === null || v === undefined || !Number.isFinite(v) ? [] : [c.yOf(c.squash(v))];
  });
}

/** Lifts a column's total label clear of each line point and the point's own label above it. */
export function clearOfLines(c: Ctx, col: StackedColumnCategory, topY: number, half = 0): number {
  if (c.bar) return topY;
  const ci = c.columns.indexOf(col);
  const labelH = c.fs * 1.2 + 2;
  const obstacles = c.lines
    .map((si) => {
      const v = col.values[si];
      if (v === null || v === undefined || !Number.isFinite(v)) return null;
      const ly = c.yOfSeries(si, v);
      const mode = c.series[si]!.labels ?? "none";
      const last = c.columns.findLastIndex((k) => Number.isFinite(k.values[si] ?? NaN));
      const labeled = mode === "all" || (mode === "last" && ci === last);
      // The line's run to each neighbour, as far as the label reaches.
      const ys = [ly];
      for (const k of half > 0 ? [ci - 1, ci + 1] : []) {
        const nv = c.columns[k]?.values[si];
        if (nv === null || nv === undefined || !Number.isFinite(nv)) continue;
        const t = Math.min(1, half / Math.abs(c.xAt(k) - c.xAt(ci) || 1));
        ys.push(ly + (c.yOfSeries(si, nv) - ly) * t);
      }
      const hi = Math.min(...ys);
      return { top: hi - 4 - (labeled ? c.fs * 1.2 + 2 : 0), bottom: Math.max(...ys) + 3 };
    })
    .filter((o) => o !== null)
    .concat(netLevels(c, ci).map((ly) => ({ top: ly - 4, bottom: ly + 3 })))
    .sort((p, q) => q.bottom - p.bottom);
  let y = topY;
  for (const o of obstacles) if (y - labelH < o.bottom && y > o.top) y = o.top;
  return y;
}

function drawConnectors(slide: Slide, c: Ctx, bars: BarGeom[]): void {
  for (let ci = 0; ci < bars.length - 1; ci++) {
    const a = bars[ci]!;
    const b = bars[ci + 1]!;
    for (const si of c.order) {
      const ya = a.segTops[si];
      const yb = b.segTops[si];
      if (ya === undefined || yb === undefined) continue;
      const conn = addSegment(slide, c.map({ x: a.x + a.w, y: ya }), c.map({ x: b.x, y: yb }));
      conn.lineFormat.color = "#94A3B8";
      conn.lineFormat.weight = 0.6;
      conn.lineFormat.presetDash = "dot";
    }
  }
}

/** think-cell's Net Line: a level across each column, joined by connectors or as steps. */
/** Each net line's segments on the slide: a level across each column and its joins. */
function netSegments(c: Ctx, bars: { x: number; w: number }[]): { si: number; seg: [Pt, Pt] }[] {
  const out: { si: number; seg: [Pt, Pt] }[] = [];
  for (const si of c.nets) {
    const join = c.series[si]!.netJoin ?? "none";
    const levels = bars.map((b, ci) => {
      const v = c.columns[ci]?.values[si];
      if (v === null || v === undefined || !Number.isFinite(v)) return null;
      const y = c.yOf(c.squash(v));
      if (join !== "step") return { x0: b.x, x1: b.x + b.w, y };
      const prev = bars[ci - 1];
      const next = bars[ci + 1];
      return {
        x0: prev ? (prev.x + prev.w + b.x) / 2 : b.x,
        x1: next ? (b.x + b.w + next.x) / 2 : b.x + b.w,
        y,
      };
    });
    const rule = (p: Pt, q: Pt) => out.push({ si, seg: [p, q] });
    levels.forEach((l, ci) => {
      if (!l || l.y < 0 || l.y > c.valLen) return;
      rule(c.map({ x: l.x0, y: l.y }), c.map({ x: l.x1, y: l.y }));
      const n = levels[ci + 1];
      if (join === "none" || !n || n.y < 0 || n.y > c.valLen) return;
      rule(c.map({ x: l.x1, y: l.y }), c.map({ x: n.x0, y: n.y }));
    });
  }
  return out;
}

function drawNetLines(slide: Slide, c: Ctx, bars: BarGeom[]): void {
  for (const { si, seg } of netSegments(c, bars)) {
    const spec = c.series[si]!;
    const shape = addSegment(slide, seg[0], seg[1]);
    shape.lineFormat.color = spec.color;
    shape.lineFormat.weight = 1.5;
    if ((spec.lineStyle ?? "dash") === "dash") shape.lineFormat.presetDash = "dash";
    (c.rules ??= []).push(seg);
  }
}

function drawValueLine(slide: Slide, c: Ctx): void {
  const line = c.state.valueLine;
  if (!line || c.is100) return;
  const vy = c.yOf(c.squash(line.value));
  if (vy < 0 || vy > c.valLen) return;
  const color = line.color ?? "#475569";
  const a = c.map({ x: 0, y: vy });
  const b = c.map({ x: c.catLen, y: vy });
  const shape = addSegment(slide, a, b);
  shape.lineFormat.color = color;
  shape.lineFormat.weight = 1;
  shape.lineFormat.presetDash = "dash";
  (c.rules ??= []).push([a, b]);
  const text = line.label ?? c.fmt(line.value);
  if (!text) return;
  const tw = textWidth(text, c.fs);
  const bw = Math.max(96, tw + 8);
  const h = c.fs * 1.5;
  if (c.bar) {
    const box = { left: a.x - bw / 2, top: a.y - h, width: bw, height: h };
    (c.segInk ??= []).push({
      left: a.x - tw / 2,
      top: a.y - c.fs * 1.2,
      width: tw,
      height: c.fs * 1.2,
    });
    addLabel(slide, text, box, {
      size: c.fs,
      color,
      bold: true,
      align: "Center",
      valign: "Bottom",
    });
    return;
  }
  const spot = valueLineSpot(c, a, b, tw);
  (c.segInk ??= []).push(spot.ink);
  addLabel(
    slide,
    text,
    { ...spot.box, width: bw, left: spot.right ? spot.box.left - bw + tw + 1 : spot.box.left },
    {
      size: c.fs,
      color,
      bold: true,
      align: spot.right ? "Right" : "Left",
      valign: spot.above ? "Bottom" : "Top",
    },
  );
}

/** The value line's name: above its right end, else its left end, else below, off every series line. */
function valueLineSpot(c: Ctx, a: Pt, b: Pt, tw: number) {
  const f = lineFrame(c);
  const paths = [...c.lines, ...c.nets].map((si) => linePath(f, si).map((p) => p && c.map(p)));
  const crossed = (r: Rect) =>
    paths.some((pts) =>
      pts.some((p, i) => {
        const q = pts[i + 1];
        return !!p && !!q && segmentMeets(p, q, r);
      }),
    );
  const ih = c.fs * 1.2;
  const spots = [
    { right: true, above: true },
    { right: false, above: true },
    { right: true, above: false },
    { right: false, above: false },
  ].map((s) => {
    const left = s.right ? b.x - 1 - tw : a.x + 4;
    const top = s.above ? a.y - 1 - ih : a.y + 2;
    const ink = { left, top, width: tw, height: ih };
    return {
      ...s,
      ink,
      box: { left, top: s.above ? a.y - 1 - c.fs * 1.5 : a.y + 1, height: c.fs * 1.5 },
    };
  });
  return (
    spots.find((s) => !crossed(s.ink) && !(c.segInk ?? []).some((r) => boxesMeet(r, s.ink))) ??
    spots[0]!
  );
}

type ArrowEnd = { idx: number; cx: number; topY: number; value: number };

/** The series an arrow joins: the one named, else the first line of a chart without columns. */
function arrowSeries(c: Ctx, name?: string): number {
  const named = c.series.findIndex((s) => s.name === name);
  if (named >= 0) return named;
  return c.order.length ? -1 : (c.lines[0] ?? -1);
}

/** Where an arrow attaches on a category: a line's point, the stack's top, or one series' bar in a cluster. */
function arrowEnds(c: Ctx, bars: BarGeom[], spec: { from: string; to: string; series?: string }) {
  const a = bars.find((g) => g.label === spec.from);
  const b = bars.find((g) => g.label === spec.to);
  if (!a || !b || a.idx === b.idx) return null;
  const line = arrowSeries(c, spec.series);
  const pick = (g: BarGeom): ArrowEnd => {
    if (line >= 0 && isLine(c.series[line])) {
      const value = c.columns[g.idx]!.values[line] ?? 0;
      return { idx: g.idx, cx: g.cx, topY: c.yOfSeries(line, value), value };
    }
    if (!c.clustered) return { idx: g.idx, cx: g.cx, topY: g.topY, value: g.total };
    const si = Math.max(
      0,
      c.state.series.findIndex((s) => s.name === spec.series),
    );
    const u = g.units[si] ?? { cx: g.cx, topY: g.topY, value: 0 };
    return { idx: g.idx, cx: u.cx, topY: u.topY, value: u.value };
  };
  return { from: pick(a), to: pick(b) };
}

/** The highest end between two categories, over every bar and line point drawn there. */
function pointLabeled(c: Ctx, si: number, ci: number): boolean {
  const mode = c.series[si]!.labels ?? "none";
  const last = c.columns.findLastIndex((k) => Number.isFinite(k.values[si] ?? NaN));
  return mode === "all" || (mode === "last" && ci === last);
}

function peakTop(c: Ctx, bars: BarGeom[], a: ArrowEnd, b: ArrowEnd): number {
  const span = bars.slice(Math.min(a.idx, b.idx), Math.max(a.idx, b.idx) + 1);
  // A labelled point reaches a label higher; a total lifted over it starts from there.
  const linesAt = (g: BarGeom) => [
    ...c.lines.map(
      (si) =>
        c.yOfSeries(si, c.columns[g.idx]!.values[si] ?? 0) -
        (pointLabeled(c, si, g.idx) ? c.fs * 1.2 + 6 : 0),
    ),
    ...netLevels(c, g.idx),
  ];
  const barTop = (g: BarGeom) =>
    c.showTotals ? clearOfLines(c, c.columns[g.idx]!, g.topY) : g.topY;
  const barsAt = (g: BarGeom) =>
    c.clustered ? g.units.flatMap((u) => (u ? [u.topY] : [])) : c.order.length ? [barTop(g)] : [];
  return Math.min(c.valLen, ...span.flatMap((g) => [...barsAt(g), ...linesAt(g)]));
}

/** CAGR arrows: think-cell's level arrow with a "+x% p.a." pill above it, clear of the tallest bar. */
function drawCagrArrows(slide: Slide, c: Ctx, bars: BarGeom[]): void {
  const sp = spacing(c.bar, c.labelReach, c.fs);
  c.state.cagrArrows.forEach((spec, i) => {
    const ends = arrowEnds(c, bars, spec);
    if (!ends) return;
    const { from, to } = ends;
    const steps = Math.abs(to.idx - from.idx);
    const periods = cagrPeriods(spec.from, spec.to, steps);
    const cagr = from.value > 0 && to.value > 0 ? (to.value / from.value) ** (1 / periods) - 1 : 0;
    const midY = Math.min(
      Math.max(-c.labelReach - 200, peakTop(c, bars, from, to) - sp.cagrClear - i * sp.cagrStep),
      diffTopUnder(c, bars, from.idx, to.idx) - 6,
    );
    const p = c.map({ x: from.cx, y: midY });
    const q = c.map({ x: to.cx, y: midY });
    addCagrArrow(slide, p.x, p.y, q.x, q.y, `${fmtSignedPct(cagr, 0)} p.a.`, {
      caption: spec.caption,
      captionSide: c.captionSide,
      fontSize: c.fs,
    });
  });
}

/** The bracket's level of difference arrow i, clear of every bar it spans. */
function diffPeakY(c: Ctx, bars: BarGeom[], i: number, from: ArrowEnd, to: ArrowEnd): number {
  const sp = spacing(c.bar, c.labelReach, c.fs);
  return peakTop(c, bars, from, to) - sp.diffClear - pillHeight(c.fs) - i * sp.diffStep;
}

/** The highest reach of any difference arrow, pill and caption, that shares columns a..b. */
function diffTopUnder(c: Ctx, bars: BarGeom[], a: number, b: number): number {
  const [lo, hi] = [Math.min(a, b), Math.max(a, b)];
  return Math.min(
    Infinity,
    ...c.state.diffArrows.flatMap((spec, i) => {
      const ends = arrowEnds(c, bars, spec);
      if (!ends || Math.max(ends.from.idx, ends.to.idx) < lo) return [];
      if (Math.min(ends.from.idx, ends.to.idx) > hi) return [];
      const reach = pillReach(c.bar, "+00%", c.fs, spec.caption) + pillHeight(c.fs) / 2;
      return [diffPeakY(c, bars, i, ends.from, ends.to) - reach];
    }),
  );
}

/** Level difference arrows: a stepped bracket with an oval pill. */
function drawDiffArrows(slide: Slide, c: Ctx, bars: BarGeom[]): void {
  const sp = spacing(c.bar, c.labelReach, c.fs);
  c.state.diffArrows.forEach((spec, i) => {
    const ends = arrowEnds(c, bars, spec);
    if (!ends) return;
    const { from, to } = ends;
    const delta = to.value - from.value;
    const pct = from.value !== 0 ? delta / Math.abs(from.value) : 0;
    const pillText =
      spec.mode === "percent" ? fmtSignedPct(pct, 0) : `${delta > 0 ? "+" : ""}${c.fmt(delta)}`;
    const peakY = diffPeakY(c, bars, i, from, to);
    const a = { x: from.cx, y: from.topY - sp.diffClear };
    const d = { x: to.cx, y: Math.max(to.topY - sp.diffClear, peakY + 4) };
    const path = [a, { x: from.cx, y: peakY }, { x: to.cx, y: peakY }, d].map(c.map) as [
      Pt,
      Pt,
      Pt,
      Pt,
    ];
    addElbowArrow(slide, path, pillText, {
      caption: spec.caption,
      captionSide: c.captionSide,
      fontSize: c.fs,
    });
  });
}

/** think-cell series labels: each series named beside its segment in the last column, or its line's last point. */
function drawSeriesLabels(slide: Slide, c: Ctx, bars: BarGeom[]): void {
  const last = bars[bars.length - 1];
  if (seriesOnLeft(c)) {
    if (last) drawSeriesCagrLabels(slide, c, last);
    return drawLeadSeriesLabels(slide, c, bars);
  }
  if (!last) return;
  const col = c.columns[last.idx]!;
  const items: { si: number; y: number; h: number; x: number; w: number; size?: number }[] = [];
  const axisRight = endAxisGut(c);
  const push = (si: number, y: number) => {
    const own = nameStart(c, last, si);
    // Names go past a secondary axis's tick labels.
    const x = axisRight ? Math.max(own, c.catLen + axisRight) : own;
    // A name wider than the room to the frame's edge wraps there.
    const w = Math.max(c.fs * 3, c.right - c.map({ x, y: 0 }).x);
    const h = c.fs * (1.2 * wrapLines(c.series[si]!.name, c.fs, w - 8) + 0.3);
    items.push({ si, y, h, x, w });
  };
  let below = c.valLen;
  for (const si of c.order) {
    const top = last.segTops[si] ?? below;
    // An area that tapers to nothing still names its band, at the edge where it ends.
    const tapered = c.area && c.columns.some((cl) => (cl.values[si] ?? 0) > 0);
    if ((col.values[si] ?? 0) > 0 || tapered) push(si, (top + below) / 2);
    below = top;
  }
  // A line whose last cells are blank is named at the level where it ends.
  const endValue = (si: number) => c.columns.findLast((cl) => cl.values[si] != null)?.values[si];
  for (const si of c.lines) push(si, c.yOfSeries(si, endValue(si) ?? 0));
  const bottom = c.area || c.seriesCagr ? c.valLen - 2 : c.valLen + c.fs;
  const size = seriesNameSize(c, items, bottom + c.fs);
  for (const it of items) {
    it.size = size;
    it.h = size * (1.2 * wrapLines(c.series[it.si]!.name, size, it.w - 8) + 0.3);
  }
  // An area's last category name hangs past the plot's end, under the names.
  spread(items, size * 1.25, -c.fs, bottom);
  drawSeriesCagrLabels(slide, c, last, items);
  for (const item of items) addSeriesName(slide, c, item);
}

/** One size for the series names: each word fits its column and the names stack within the plot's height. */
function seriesNameSize(c: Ctx, items: { si: number; w: number }[], span: number): number {
  const floor = shrinkFloor(c.fs);
  const fits = (size: number) => {
    let total = 0;
    for (const it of items) {
      const name = c.series[it.si]!.name;
      const word = Math.max(...name.split(/\s+/).map((wd) => textWidth(wd, size)));
      if (word > it.w - 8) return false;
      total += size * (1.2 * wrapLines(name, size, it.w - 8) + 0.3);
    }
    return total <= span;
  };
  let size = c.fs;
  while (size > floor && !fits(size)) size = Math.max(floor, size - 0.5);
  return size;
}

/** Room the tick labels of a value axis right of the plot take, with a gap. */
function endAxisGut(c: Ctx): number {
  const sec = c.sec && c.state.secondaryAxis !== false ? c.sec : null;
  if (sec)
    return (
      tickGutter(sec.min, sec.max, (v) => c.fmtSeries(c.lines.find(c.onSecondary)!, v), c.fs) + 8
    );
  return c.showAxis && axisAtEnd(c, c.sec) ? tickGutter(c.yMin, c.yMax, c.fmt, c.fs) + 8 : 0;
}

/** One series name right of the plot, past the category axis and any point label it would cover. */
function addSeriesName(
  slide: Slide,
  c: Ctx,
  {
    si,
    y,
    h,
    x: at,
    w,
    size = c.fs,
  }: { si: number; y: number; h: number; x: number; w: number; size?: number },
): void {
  const x = at < c.catLen && Math.abs(y - c.valLen) < h / 2 - 2 ? c.catLen + 4 : at;
  const p = c.map({ x, y });
  const ser = c.series[si]!;
  const box = { left: p.x, top: p.y - h / 2, width: w, height: h };
  for (const b of c.segInk ?? [])
    if (boxesMeet(b, { ...box, width: Math.min(w, textWidth(ser.name, size) + 4) }))
      box.left = Math.max(box.left, b.left + b.width + 2);
  addLabel(slide, ser.name, box, {
    size,
    color: isLine(ser) ? legible(ser.color) : INK,
    align: "Left",
  });
}

/** Where a series name right of the last column starts: past its point label and its Series CAGR. */
function nameStart(c: Ctx, last: BarGeom, si: number): number {
  const tail = isLine(c.series[si]) && (c.series[si]!.labels ?? "none") !== "none";
  const value = c.columns[last.idx]!.values[si] ?? 0;
  const valueW = tail ? textWidth(c.fmtSeries(si, value), c.fs) / 2 + 4 : 0;
  const cagrW = c.seriesCagr?.[si] != null ? cagrColumnW(c) : 0;
  return (c.order.length && !c.area ? last.x + last.w + 6 : last.cx + 8 + valueW) + cagrW;
}

/** Series CAGR labels in a column right of the last stack, level with each series' name or segment. */
function drawSeriesCagrLabels(
  slide: Slide,
  c: Ctx,
  last: BarGeom,
  named?: { si: number; y: number }[],
): void {
  const rates = c.seriesCagr;
  if (!rates) return;
  const w = cagrColumnW(c);
  const own = c.area ? last.cx + 8 : last.x + last.w + 6;
  const axisRight = endAxisGut(c);
  const x = axisRight ? Math.max(own, c.catLen + axisRight) : own;
  const col = c.columns[last.idx]!;
  let below = c.valLen;
  const items: { si: number; y: number; h: number }[] = [];
  for (const si of c.order) {
    const top = last.segTops[si] ?? below;
    if ((col.values[si] ?? 0) > 0 && rates[si] != null)
      items.push({ si, y: (top + below) / 2, h: c.fs * 1.5 });
    below = top;
  }
  if (!named)
    spread(items, c.fs * 1.25, -c.fs, c.area || c.seriesCagr ? c.valLen - 2 : c.valLen + c.fs);
  for (const it of items) {
    const y = named?.find((n) => n.si === it.si)?.y ?? it.y;
    const p = c.map({ x, y });
    const text = fmtSignedPct(rates[it.si]!, 0);
    const box = { left: p.x, top: p.y - it.h / 2, width: w, height: it.h };
    const inkW = textWidth(text, c.fs) + 4;
    // A rate steps right of a total label it would cover; names then step past the rate.
    for (const ink of c.segInk ?? [])
      if (boxesMeet(ink, { ...box, width: inkW }))
        box.left = Math.max(box.left, ink.left + ink.width + 2);
    (c.segInk ??= []).push({ ...box, width: inkW });
    addLabel(slide, text, box, { size: c.fs, color: INK, align: "Left" });
  }
}

/** Series names right-aligned left of the first column, each level with its segment. */
function drawLeadSeriesLabels(slide: Slide, c: Ctx, bars: BarGeom[]): void {
  const first = bars[0];
  if (!first) return;
  const col = c.columns[first.idx]!;
  const room = c.map({ x: first.x - 6, y: 0 }).x - (c.right - c.state.widthPt);
  const items: { si: number; y: number; h: number; w: number }[] = [];
  let below = c.valLen;
  for (const si of c.order) {
    const top = first.segTops[si] ?? below;
    if ((col.values[si] ?? 0) > 0) items.push({ si, y: (top + below) / 2, h: 0, w: room });
    below = top;
  }
  // All names share one size; a name wider than the gutter wraps inside the frame.
  const size = seriesNameSize(c, items, c.valLen + 2 * c.fs);
  const sizeOf = (name: string, cut = 0) => {
    const w = Math.min(textWidth(name, size) + 8, room - cut);
    return { w, h: size * 1.2 * wrapLines(name, size, w - 8) + size * 0.3 };
  };
  for (const it of items)
    it.h = Math.max(sizeOf(c.series[it.si]!.name).h - size * 0.3, size * 1.25);
  spread(items, size * 1.25, -c.fs, c.valLen + c.fs);
  for (const { si, y } of items) {
    const p = c.map({ x: first.x - 6, y });
    const name = c.series[si]!.name;
    // A total or stamp wider than the first column reaches into the gutter; the name ends left of it.
    const h0 = sizeOf(name).h;
    const edge = Math.min(
      p.x,
      ...(c.segInk ?? [])
        .filter((b) => b.top < p.y + h0 / 2 && b.top + b.height > p.y - h0 / 2 && b.left < p.x)
        .map((b) => b.left - 3),
    );
    const { w, h } = sizeOf(name, p.x - edge);
    addLabel(
      slide,
      name,
      { left: edge - w, top: p.y - h / 2, width: w, height: h },
      {
        size,
        color: INK,
        align: "Right",
      },
    );
  }
}

function drawLegend(slide: Slide, c: Ctx): void {
  if (!c.legendBox || c.series.length === 0) return;
  addManagedLegend(slide, legendItems(c), c.legendBox, {
    layout: c.legendLayout,
    fontSize: legendFont(c, c.legendBox.width),
  });
}

function lineFrame(c: Ctx): LineFrame {
  return {
    ...c,
    series: c.series,
    avoid: (c.segInk ??= []),
    rules: c.rules,
    interpolate: c.state.interpolate,
  };
}

const primaryScale = (c: Ctx) => ({
  min: c.yMin,
  max: c.yMax,
  yOf: (v: number) => c.yOf(c.squash(v)),
  fmt: c.fmt,
  ticks: c.logTicks,
});

/** think-cell's value axis title: the unit, left-aligned over the axis labels. */
function drawAxisTitle(slide: Slide, c: Ctx, t: NonNullable<Ctx["title"]>): void {
  const text = c.state.axisTitle ?? "";
  const need = textWidth(text, c.fs) + 8;
  const axisX = c.map({ x: t.end ? c.catLen : 0, y: 0 }).x;
  const left = t.end ? Math.max(c.right - c.state.widthPt, axisX + t.gut - need) : axisX - t.gut;
  const width = t.end ? axisX + t.gut - left : Math.min(need, c.right - left);
  addLabel(
    slide,
    text,
    { left, top: t.top, width, height: t.h },
    { size: c.fs, color: "#000000", align: t.end ? "Right" : "Left", valign: "Bottom" },
  );
}

/** Value axes: the primary at the plot's start, the secondary right of a column chart. */
function drawAxes(slide: Slide, c: Ctx): void {
  const f = lineFrame(c);
  if (c.showAxis) drawValueAxis(slide, f, primaryScale(c), axisAtEnd(c, c.sec) ? "end" : "start");
  if (c.showAxis && c.title) drawAxisTitle(slide, c, c.title);
  const sec = c.sec;
  if (sec && !c.bar && c.state.secondaryAxis !== false) {
    const yOf = (v: number) => (1 - (v - sec.min) / (sec.max - sec.min)) * c.valLen;
    const fmt = (v: number) => c.fmtSeries(c.lines.find(c.onSecondary)!, v);
    drawValueAxis(slide, f, { ...sec, yOf, fmt }, "end");
  }
}

function drawLines(slide: Slide, c: Ctx): void {
  const f = lineFrame(c);
  const bars = c.state.errorBars ?? [];
  if (c.bar) drawProfileLines(slide, f);
  drawErrorBars(slide, f, bars);
  drawPointLabels(slide, f, bars);
}

/**
 * Renders a think-cell column, bar, line or combination chart onto `slide` at `offset`
 * as a native OOXML `c:chart` plus managed think-cell overlay shapes (top-level siblings, matching
 * real think-cell). When `tagId` is provided, every emitted shape receives `THINKCELL_ID` and
 * `THINKCELL_TYPE` tags so agents and tools can address the logical chart as a unit.
 */
/** The outer corners of each segment or bar, each column's base, and each line point. */
function categoryPoints(c: Ctx, ci: number): ConnectPoint[] {
  const col = c.columns[ci]!;
  const name = (si: number) => c.state.series[si]?.name ?? "";
  const [a, b] = c.bar ? ["top", "bottom"] : ["left", "right"];
  const at = (id: string, label: string, p: Pt): ConnectPoint => ({
    id: `${col.label}|${id}`,
    label: `${col.label} · ${label}`,
    ...c.map(p),
  });
  const pair = (id: string, label: string, x: number, w: number, y: number) =>
    c.area
      ? [at(id, label, { x: c.xAt(ci), y })]
      : [at(`${id}|a`, `${label} ${a}`, { x, y }), at(`${id}|b`, `${label} ${b}`, { x: x + w, y })];
  const x = c.xAt(ci) - c.barW / 2;
  const points = c.order.length ? pair("", "base", x, c.barW, c.valLen) : [];
  if (c.clustered)
    c.order.forEach((si, k) => {
      const y = c.yOf(c.squash(Math.max(0, col.values[si] ?? 0)));
      points.push(...pair(name(si), name(si), x + k * c.unitW, c.unitW, y));
    });
  else
    for (const s of stackSpans(c, col, c.denoms[ci]!))
      if (s.raw > 0) points.push(...pair(name(s.si), name(s.si), x, c.barW, s.yTop));
  for (const si of c.lines)
    points.push(at(name(si), name(si), { x: c.xAt(ci), y: c.yOfSeries(si, col.values[si] ?? 0) }));
  return points;
}

/** Where a universal connector can attach to the chart, in its own points. */
/** Points per value unit on the primary axis; null when the axis is not linear (100% or log). */
export function valueScaleOf(state: StackedColumnState): number | null {
  const c = layout(state, { left: 0, top: 0 });
  if (c.is100 || logActive(c) || state.valueBreak) return null;
  return c.valLen / (c.yMax - c.yMin || 1);
}

/** think-cell's Same Scale: every linear chart gets the smallest points-per-unit, so equal values are equally long. */
export function sameScale(states: StackedColumnState[]): StackedColumnState[] {
  let out: StackedColumnState[] = states.map((s) => ({ ...s, axisMax: undefined }));
  for (let pass = 0; pass < 3; pass++) {
    const scales = out.map(valueScaleOf);
    const k = Math.min(...scales.filter((v): v is number => v !== null));
    if (!Number.isFinite(k)) return out;
    out = out.map((s, i) => {
      if (scales[i] === null) return s;
      const c = layout(s, { left: 0, top: 0 });
      return { ...s, axisMax: c.yMin + c.valLen / k };
    });
  }
  return out;
}

export function columnChartPoints(state: StackedColumnState): ConnectPoint[] {
  const c = layout(state, { left: 0, top: 0 });
  return c.columns.flatMap((_, ci) => categoryPoints(c, ci));
}

export function renderStackedColumn(
  slide: Slide,
  state: StackedColumnState,
  offset: { left: number; top: number } = { left: 0, top: 0 },
  tagId?: string,
): void {
  const beforeCount = slide.shapes.items.length;
  const c = layout(state, offset);
  if (state.gridlines && !c.is100) drawGridlines(slide, lineFrame(c), primaryScale(c));
  addNativeChart(slide, c);
  drawAxes(slide, c);
  drawBaseline(slide, c);
  drawCategoryBreaks(slide, c);
  drawDataTable(slide, c);
  const bars = drawBars(slide, c);
  drawValueBreaks(slide, c, bars);
  if (state.showConnectors && !c.clustered && !c.area) drawConnectors(slide, c, bars);
  drawValueLine(slide, c);
  drawNetLines(slide, c, bars);
  drawLines(slide, c);
  drawCagrArrows(slide, c, bars);
  drawDiffArrows(slide, c, bars);
  if (c.legendPos === "series") drawSeriesLabels(slide, c, bars);
  else {
    drawLegend(slide, c);
    if (bars.length) drawSeriesCagrLabels(slide, c, bars[bars.length - 1]!);
  }
  if (!tagId) return;
  const shapes = slide.shapes.items;
  for (let i = beforeCount; i < shapes.length; i++) {
    shapes[i]!.tags.add("THINKCELL_ID", tagId);
    shapes[i]!.tags.add("THINKCELL_TYPE", "reducto.stackedColumn");
  }
}

/** The element's name as think-cell's Elements menu calls it. */
export function chartTitle(s: StackedColumnState): string {
  const lines = s.series.filter(isLine).length;
  const bar = s.orientation === "bar";
  if (lines > 0 && lines === s.series.length) {
    if (s.errorBars?.length) return bar ? "Football Field" : "Line Chart";
    return bar ? "Profile Chart" : "Line Chart";
  }
  if (lines > 0) return "Combination Chart";
  if (s.area) return layoutOf(s) === "100%" ? "100% Area Chart" : "Area Chart";
  const kind = { stacked: "Stacked", "100%": "100% Stacked", clustered: "Clustered" }[layoutOf(s)];
  return `${kind} ${bar ? "Bar" : "Column"}`;
}

export const stackedColumnComponent: PptxComponent<StackedColumnState> = {
  type: "reducto.stackedColumn",
  fallback: (state) =>
    chartFallback(state, (slide) => {
      // Pin the group's natural bounds to [0, 0, widthPt, heightPt] so datasheet re-renders never shift or resize it.
      const frame = slide.shapes.addGeometricShape("Rectangle", {
        left: 0,
        top: 0,
        width: state.widthPt,
        height: state.heightPt,
      });
      frame.fill.clear();
      frame.lineFormat.visible = false;
      renderStackedColumn(slide, state);
    }),
};
