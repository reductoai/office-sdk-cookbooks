import * as z from "zod";
import { Datasheet } from "./shared.ts";
import { LabelOverride } from "./labels.ts";

/** A reference line across the plot at `value`. */
export const ValueLine = z.strictObject({
  value: z.number(),
  label: z.string().optional(),
  color: z.string().optional(),
});
export type ValueLine = z.infer<typeof ValueLine>;

export const ReferenceLine = ValueLine.extend({
  axis: z.enum(["primary", "secondary"]).optional(),
  extend: z.boolean().optional(),
});
export type ReferenceLine = z.infer<typeof ReferenceLine>;

export const AverageLine = z.strictObject({
  series: z.string().min(1).optional(),
  weightBy: z.string().min(1).optional(),
  label: z.string().optional(),
  color: z.string().optional(),
});
export type AverageLine = z.infer<typeof AverageLine>;

export const Callout = z.strictObject({
  category: z.string().regex(/\S/),
  series: z.string().regex(/\S/),
  text: z.string().regex(/\S/),
  color: z.string().optional(),
});
export type Callout = z.infer<typeof Callout>;

/** A value-axis break: values from `from` to `to` share a short gap, so an outlier stays on the plot. */
export const ValueBreak = z.strictObject({
  from: z.number(),
  to: z.number(),
  style: z.enum(["straight", "wiggle"]).optional(),
});
export type ValueBreak = z.infer<typeof ValueBreak>;

// The series records live here, not in lines.ts, which imports this file: a schema is a value, so the cycle would
// read one before it is defined. lines.ts re-exports them.
export const MarkerShape = z.enum(["none", "circle", "square", "diamond", "triangle"]);
export type MarkerShape = z.infer<typeof MarkerShape>;
export const LineStyle = z.enum(["solid", "dash", "none"]);
export type LineStyle = z.infer<typeof LineStyle>;
export const PointLabels = z.enum(["none", "all", "last"]);
export type PointLabels = z.infer<typeof PointLabels>;

export const UnitFormat = z.strictObject({
  prefix: z.string().optional(),
  suffix: z.string().optional(),
  decimals: z.number().optional(),
});
export type UnitFormat = z.infer<typeof UnitFormat>;

/** A datasheet series, drawn as columns or as a line. */
export const SeriesSpec = z.strictObject({
  name: z.string().regex(/\S/),
  color: z.string(),
  /** A net line draws a level across each column; it does not stack. */
  /** A table series leaves the chart for a row of the data table under the category axis. */
  type: z.enum(["column", "line", "net", "table"]).optional(),
  /** How a net line's levels join: not at all, by diagonal connectors, or as a step line. */
  netJoin: z.enum(["none", "connectors", "step"]).optional(),
  /** A line on the secondary axis gets its own scale, shown on the right. */
  axis: z.enum(["primary", "secondary"]).optional(),
  marker: MarkerShape.optional(),
  smooth: z.boolean().optional(),
  lineStyle: LineStyle.optional(),
  labels: PointLabels.optional(),
  /** A data table row's own number format; the chart's by default. */
  unit: UnitFormat.optional(),
});
export type SeriesSpec = z.infer<typeof SeriesSpec>;

/** Error bars: at each category, a bar that spans two series' points (football field charts). */
export const ErrorBarSpec = z.strictObject({
  from: z.string(),
  to: z.string(),
  color: z.string().optional(),
  weight: z.number().optional(),
  /** False draws a plain dumbbell connector and keeps both series in the legend. */
  caps: z.boolean().optional(),
});
export type ErrorBarSpec = z.infer<typeof ErrorBarSpec>;

export const StackedColumnCategory = z.strictObject({
  label: z.string().regex(/\S/),
  /** A null is a blank cell: no column segment, and a gap in a line. */
  values: z.array(z.number().nullable()),
  /** The 100%= cell: the absolute value a 100% column's full height stands for. */
  hundred: z.number().optional(),
});
export type StackedColumnCategory = z.infer<typeof StackedColumnCategory>;

export const CagrArrowSpec = z.strictObject({
  from: z.string(),
  to: z.string(),
  caption: z.string().optional(),
  /** In a clustered chart, the series whose bars the arrow joins (default: the first). */
  series: z.string().optional(),
  /** Series CAGR: each stacked series' own CAGR right of the last column. */
  seriesLabels: z.boolean().optional(),
  /**
   * The time from `from` to `to` in years, for a rate per year whatever the category labels. By default the rate
   * is per year when both labels are periods (2024, FY24, 2030E, Q1-24, 1Q24, H1 2024, Jan-24, 2024-01; Q3 or Mar
   * without a year count one period per category), and otherwise per category step, captioned "per period", not "p.a.".
   */
  years: z.number().positive().optional(),
});
export type CagrArrowSpec = z.infer<typeof CagrArrowSpec>;

export const LevelDiffArrowSpec = z.strictObject({
  from: z.string(),
  to: z.string(),
  mode: z.enum(["percent", "delta"]),
  caption: z.string().optional(),
  /** In a clustered chart, the series whose bars the arrow joins (default: the first). */
  series: z.string().optional(),
});
export type LevelDiffArrowSpec = z.infer<typeof LevelDiffArrowSpec>;

/** The column chart family: one datasheet, drawn stacked, 100% stacked or clustered. */
export const ChartLayout = z.enum(["stacked", "100%", "clustered"]);
export type ChartLayout = z.infer<typeof ChartLayout>;
/** A bar chart is a column chart turned on its side: categories run down, values run right. */
export const ChartOrientation = z.enum(["column", "bar"]);
export type ChartOrientation = z.infer<typeof ChartOrientation>;
/** The order of segments within a stack (or bars within a cluster). */
export const SegmentOrder = z.enum(["sheet", "reverse"]);
export type SegmentOrder = z.infer<typeof SegmentOrder>;
/** The order of categories along the axis; the extent orders sort by each category's total. */
export const CategoryOrder = z.enum(["sheet", "reverse", "descending", "ascending"]);
export type CategoryOrder = z.infer<typeof CategoryOrder>;

export const StackedColumnState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  /** Draw the stacked or 100% layout as areas: one point per category, from the plot's left edge to its right. */
  area: z.boolean().optional(),
  orientation: ChartOrientation.optional(),
  layout: ChartLayout.optional(),
  /** Legacy switch for the 100% layout; `layout` wins when both are set. */
  normalized100: z.boolean().optional(),
  /** The datasheet has a 100%= row under the categories. */
  baseRow: z.boolean().optional(),
  /** The datasheet runs categories down column A (Transpose Rows and Columns). */
  transposed: z.boolean().optional(),
  segmentOrder: SegmentOrder.optional(),
  categoryOrder: CategoryOrder.optional(),
  /** What to display inside each segment: share %, raw value, both, or none. */
  segmentLabels: z.enum(["percent", "value", "both", "none"]).optional(),
  /** Whether to show bold totals past each stack (default true for stacked, false otherwise). */
  showTotals: z.boolean().optional(),
  /** Draw thin connecting lines between adjacent matching series segments. */
  showConnectors: z.boolean().optional(),
  /** Legend placement; `series` labels each series beside the last column. */
  legendPosition: z.enum(["top", "bottom", "right", "series", "none"]).optional(),
  legendLayout: z.enum(["row", "grid2"]).optional(),
  /** Gap width percentage between columns (25..250, default 75). */
  gapWidth: z.number().optional(),
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  /** Decimals of every label; by default those of the most precise value, at most 2. */
  decimals: z.number().optional(),
  /** Each series is drawn as columns (stacked or clustered) or as a line; all lines makes a line chart. */
  series: z.array(SeriesSpec),
  columns: z.array(StackedColumnCategory),
  errorBars: z.array(ErrorBarSpec).optional(),
  /** Show the primary value axis (default: only when no series is drawn as columns). */
  valueAxis: z.boolean().optional(),
  /** Where the primary value axis starts; a chart with columns always starts at 0. */
  axisMin: z.number().optional(),
  /** Where the primary value axis ends at least (a dragged axis end, or Same Scale); data above it still fits. */
  axisMax: z.number().optional(),
  /** Light horizontal rules at the value axis ticks, behind the bars (Add Gridlines). */
  gridlines: z.boolean().optional(),
  /** A 100% column chart's "← 100%" arrow right of its last column (shown by default; false hides it). */
  hundredMarker: z.boolean().optional(),
  /** The value axis title, usually its unit, over the axis labels of a column chart. */
  axisTitle: z.string().optional(),
  /** Tick labels on the opposite side: "end" puts a column chart's value axis right of the plot. */
  axisSide: z.enum(["start", "end"]).optional(),
  /** Number format of the secondary axis and the labels of its lines. */
  secondaryUnit: UnitFormat.optional(),
  /** Set false to drop the secondary axis: its lines rejoin the primary axis (a 100% chart's float above). */
  secondaryAxis: z.boolean().optional(),
  /** Where the secondary (right) value axis starts, as axisMin for the primary; automatic when left out. */
  secondaryAxisMin: z.number().optional(),
  /** Where the secondary value axis ends at least, as axisMax for the primary; data above it still fits. */
  secondaryAxisMax: z.number().optional(),
  cagrArrows: z.array(CagrArrowSpec),
  diffArrows: z.array(LevelDiffArrowSpec),
  valueLine: ReferenceLine.nullable().optional(),
  averageLines: z.array(AverageLine).optional(),
  /** Strictly increasing ISO dates projected by elapsed time on a line chart. */
  dateAxis: z.boolean().optional(),
  referenceLines: z.array(ReferenceLine).optional(),
  callouts: z.array(Callout).optional(),
  /** Value axis break: the range from..to is cut out of every bar that crosses it (not in 100% charts). */
  valueBreak: ValueBreak.nullable().optional(),
  /** Interpolate: a line runs straight across a blank cell instead of breaking. */
  interpolate: z.boolean().optional(),
  /** Logarithmic value axis; a stack of several series stays linear. */
  logScale: z.boolean().optional(),
  /** Category axis breaks: a `//` mark on the baseline just before each named column. */
  categoryBreaks: z.array(z.string()).optional(),
  /** Per-label edits: typed text, removed labels, one cell's format, moved labels; series "total" names a total. */
  labels: z.array(LabelOverride).optional(),
  /** Turn the category labels to run up (270) or down (90). */
  categoryLabelAngle: z.literal([0, 90, 270]).optional(),
  /** The value axis tick interval (a dragged tick spacing). */
  majorUnit: z.number().positive().optional(),
  /** Set false to draw the value axis without tick marks. */
  tickMarks: z.boolean().optional(),
  datasheet: Datasheet.optional(),
});
export type StackedColumnState = z.infer<typeof StackedColumnState>;

/** The stacked area chart: series named beside the last point, a value axis, no labels in the areas. */
export const DEFAULT_AREA_CHART: StackedColumnState = {
  widthPt: 864,
  heightPt: 392,
  area: true,
  legendPosition: "series",
  valueAxis: true,
  unitPrefix: "$",
  unitSuffix: "bn",
  decimals: 0,
  series: [
    { name: "Retail", color: "#1E3A5F" },
    { name: "Wholesale", color: "#2E6E9E" },
    { name: "Online", color: "#7DB3D8" },
    { name: "Licensing", color: "#CBD5E1" },
  ],
  columns: [
    { label: "2018", values: [42, 18, 9, 4] },
    { label: "2019", values: [44, 19, 12, 4] },
    { label: "2020", values: [36, 17, 21, 5] },
    { label: "2021", values: [38, 18, 27, 5] },
    { label: "2022", values: [40, 19, 31, 6] },
    { label: "2023", values: [41, 20, 36, 6] },
    { label: "2024", values: [42, 20, 41, 7] },
    { label: "2025E", values: [43, 21, 47, 7] },
  ],
  cagrArrows: [],
  diffArrows: [],
};

/** The same data as shares, on a percent axis; a series' labels come from its own `labels`. */
export const DEFAULT_AREA_100_CHART: StackedColumnState = {
  ...DEFAULT_AREA_CHART,
  layout: "100%",
  segmentLabels: "none",
};

/** A consulting-grade default: stacked AuM evolution with CAGR and difference arrows. */
export const DEFAULT_STACKED_COLUMN: StackedColumnState = {
  widthPt: 864,
  heightPt: 392,
  segmentLabels: "percent",
  showTotals: true,
  showConnectors: false,
  legendLayout: "grid2",
  gapWidth: 75,
  unitPrefix: "€",
  unitSuffix: "tn",
  decimals: 1,
  series: [
    { name: "Open-end investment funds", color: "#E06666" },
    { name: "Closed-end investment funds", color: "#D1D5DB" },
    { name: "Individual ptf mgmt – institutional", color: "#4B5563" },
    { name: "Individual ptf mgmt – retail", color: "#A61C1C" },
  ],
  columns: [
    { label: "2019", values: [1.06, 0.07, 1.03, 0.14] },
    { label: "2020", values: [1.13, 0.07, 1.08, 0.12] },
    { label: "2021", values: [1.27, 0.08, 1.09, 0.16] },
    { label: "2022", values: [1.08, 0.09, 0.9, 0.15] },
    { label: "2023", values: [1.13, 0.09, 0.92, 0.16] },
    { label: "2024", values: [1.28, 0.08, 1.0, 0.15] },
  ],
  cagrArrows: [{ from: "2019", to: "2024", caption: "CAGR" }],
  diffArrows: [{ from: "2023", to: "2024", mode: "percent", caption: "Delta" }],
  valueLine: null,
};

/** A clustered column chart: three regions side by side over four years. */
export const DEFAULT_CLUSTERED_COLUMN: StackedColumnState = {
  widthPt: 864,
  heightPt: 392,
  layout: "clustered",
  segmentLabels: "value",
  showTotals: false,
  legendPosition: "right",
  legendLayout: "row",
  gapWidth: 60,
  unitPrefix: "€",
  unitSuffix: "m",
  decimals: 0,
  series: [
    { name: "Italy", color: "#A61C1C" },
    { name: "Spain", color: "#E06666" },
    { name: "France", color: "#9CA3AF" },
  ],
  columns: [
    { label: "2021", values: [182, 121, 96] },
    { label: "2022", values: [196, 130, 101] },
    { label: "2023", values: [214, 138, 99] },
    { label: "2024", values: [241, 152, 104] },
  ],
  cagrArrows: [{ from: "2021", to: "2024", caption: "CAGR Italy", series: "Italy" }],
  diffArrows: [],
  valueLine: null,
};

/** A ranked bar chart: the leading players sorted by assets, as on a competitive-arena slide. */
export const DEFAULT_STACKED_BAR: StackedColumnState = {
  widthPt: 864,
  heightPt: 392,
  orientation: "bar",
  layout: "stacked",
  categoryOrder: "descending",
  segmentLabels: "value",
  showTotals: true,
  legendPosition: "series",
  legendLayout: "row",
  gapWidth: 50,
  unitPrefix: "€",
  unitSuffix: "bn",
  decimals: 0,
  series: [
    { name: "Retail", color: "#A61C1C" },
    { name: "Institutional", color: "#D1D5DB" },
  ],
  columns: [
    { label: "Intesa Sanpaolo", values: [128, 62] },
    { label: "Generali", values: [96, 74] },
    { label: "Amundi", values: [71, 38] },
    { label: "Mediolanum", values: [64, 12] },
    { label: "Fineco", values: [41, 9] },
    { label: "Poste Italiane", values: [33, 6] },
    { label: "Others", values: [55, 21] },
  ],
  cagrArrows: [],
  diffArrows: [],
  valueLine: null,
};

/** A line chart: two price curves, named at their last point, on a value axis. */
export const DEFAULT_LINE_CHART: StackedColumnState = {
  widthPt: 864,
  heightPt: 392,
  legendPosition: "series",
  unitPrefix: "€",
  unitSuffix: "",
  decimals: 0,
  series: [
    { name: "Baseload", color: "#A61C1C", type: "line", marker: "circle", labels: "last" },
    { name: "Wind capture", color: "#9CA3AF", type: "line", marker: "circle", labels: "last" },
  ],
  columns: [
    { label: "2015", values: [32, 29] },
    { label: "2016", values: [29, 26] },
    { label: "2017", values: [34, 31] },
    { label: "2018", values: [44, 40] },
    { label: "2019", values: [38, 33] },
    { label: "2020", values: [30, 25] },
    { label: "2021", values: [97, 80] },
    { label: "2022", values: [235, 190] },
    { label: "2023", values: [95, 75] },
    { label: "2024", values: [78, 58] },
  ],
  cagrArrows: [],
  diffArrows: [],
  valueLine: null,
};

/** A combination chart: stacked revenue columns with the EBITDA margin as a line on a secondary axis. */
export const DEFAULT_COMBO_CHART: StackedColumnState = {
  widthPt: 864,
  heightPt: 392,
  layout: "stacked",
  segmentLabels: "value",
  showTotals: true,
  legendPosition: "right",
  legendLayout: "row",
  gapWidth: 60,
  unitPrefix: "€",
  unitSuffix: "m",
  decimals: 0,
  secondaryUnit: { suffix: "%", decimals: 0 },
  series: [
    { name: "Onshore", color: "#A61C1C" },
    { name: "Offshore", color: "#E06666" },
    {
      name: "EBITDA margin",
      color: "#334155",
      type: "line",
      axis: "secondary",
      marker: "circle",
      labels: "all",
    },
  ],
  columns: [
    { label: "2020", values: [410, 120, 38] },
    { label: "2021", values: [455, 160, 41] },
    { label: "2022", values: [520, 210, 44] },
    { label: "2023", values: [610, 260, 43] },
    { label: "2024", values: [660, 330, 46] },
    { label: "2025", values: [720, 410, 48] },
  ],
  cagrArrows: [],
  diffArrows: [],
  valueLine: null,
};

/** A football field: a profile chart whose error bars span each method's low and high value. */
export const DEFAULT_FOOTBALL_FIELD: StackedColumnState = {
  widthPt: 864,
  heightPt: 392,
  orientation: "bar",
  legendPosition: "none",
  unitPrefix: "€",
  unitSuffix: "",
  decimals: 0,
  axisMin: 20,
  series: [
    { name: "Low", color: "#A61C1C", type: "line", lineStyle: "none", labels: "all" },
    { name: "High", color: "#A61C1C", type: "line", lineStyle: "none", labels: "all" },
  ],
  columns: [
    { label: "52-week trading range", values: [31, 47] },
    { label: "Analyst price targets", values: [38, 55] },
    { label: "Trading comparables", values: [35, 49] },
    { label: "Precedent transactions", values: [44, 61] },
    { label: "DCF (WACC 7–9%)", values: [40, 58] },
    { label: "LBO (IRR 20–25%)", values: [33, 45] },
  ],
  errorBars: [{ from: "Low", to: "High", weight: 16, color: "#A61C1C" }],
  cagrArrows: [],
  diffArrows: [],
  valueLine: { value: 42, label: "Current €42", color: "#334155" },
};

export const layoutOf = (s: StackedColumnState): ChartLayout => {
  const l = s.layout ?? (s.normalized100 ? "100%" : "stacked");
  return s.area && l === "clustered" ? "stacked" : l;
};

/** The sheet's categories in display order: sheet, reverse, or sorted by total (ties keep sheet order). */
export function orderedColumns(state: StackedColumnState): StackedColumnCategory[] {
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

