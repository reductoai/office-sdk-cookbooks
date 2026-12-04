import type { ValueBreak } from "./breaks.ts";
import type { ErrorBarSpec, SeriesSpec, UnitFormat } from "./lines.ts";
import type { Datasheet } from "./shared.ts";

export type StackedColumnCategory = {
  label: string;
  /** A null is a blank cell: no column segment, and a gap in a line, as think-cell leaves it. */
  values: (number | null)[];
  /** think-cell's 100%= cell: the absolute value a 100% column's full height stands for. */
  hundred?: number;
};

export type CagrArrowSpec = {
  from: string;
  to: string;
  caption?: string;
  /** In a clustered chart, the series whose bars the arrow joins (default: the first). */
  series?: string;
  /** think-cell's Series CAGR: each stacked series' own CAGR right of the last column. */
  seriesLabels?: boolean;
};

export type LevelDiffArrowSpec = {
  from: string;
  to: string;
  mode: "percent" | "delta";
  caption?: string;
  /** In a clustered chart, the series whose bars the arrow joins (default: the first). */
  series?: string;
};

/** think-cell's column chart family: one datasheet, drawn stacked, 100% stacked or clustered. */
export type ChartLayout = "stacked" | "100%" | "clustered";
/** A bar chart is a column chart turned on its side: categories run down, values run right. */
export type ChartOrientation = "column" | "bar";
/** The order of segments within a stack (or bars within a cluster). */
export type SegmentOrder = "sheet" | "reverse";
/** The order of categories along the axis; the extent orders sort by each category's total. */
export type CategoryOrder = "sheet" | "reverse" | "descending" | "ascending";

export type StackedColumnState = {
  widthPt: number;
  heightPt: number;
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  /** Draw the stacked or 100% layout as areas: one point per category, from the plot's left edge to its right. */
  area?: boolean;
  orientation?: ChartOrientation;
  layout?: ChartLayout;
  /** Legacy switch for the 100% layout; `layout` wins when both are set. */
  normalized100?: boolean;
  /** The datasheet has think-cell's 100%= row under the categories. */
  baseRow?: boolean;
  /** The datasheet runs categories down column A, think-cell's Transpose Rows and Columns. */
  transposed?: boolean;
  segmentOrder?: SegmentOrder;
  categoryOrder?: CategoryOrder;
  /** What to display inside each segment: share %, raw value, both, or none. */
  segmentLabels?: "percent" | "value" | "both" | "none";
  /** Whether to show bold totals past each stack (default true for stacked, false otherwise). */
  showTotals?: boolean;
  /** Draw thin connecting lines between adjacent matching series segments. */
  showConnectors?: boolean;
  /** Legend placement; `series` labels each series beside the last column, as think-cell does. */
  legendPosition?: "top" | "bottom" | "series" | "none";
  legendLayout?: "row" | "grid2";
  /** Gap width percentage between columns (25..250, default 75). */
  gapWidth?: number;
  unitPrefix?: string;
  unitSuffix?: string;
  decimals?: number;
  /** Each series is drawn as columns (stacked or clustered) or as a line; all lines makes a line chart. */
  series: SeriesSpec[];
  columns: StackedColumnCategory[];
  errorBars?: ErrorBarSpec[];
  /** Show the primary value axis (default: only when no series is drawn as columns). */
  valueAxis?: boolean;
  /** Where the primary value axis starts; a chart with columns always starts at 0. */
  axisMin?: number;
  /** Where the primary value axis ends at least (think-cell's dragged axis end and Same Scale); data above it still fits. */
  axisMax?: number;
  /** Light horizontal rules at the value axis ticks, behind the bars (think-cell's Add Gridlines). */
  gridlines?: boolean;
  /** The value axis title, usually its unit, over the axis labels of a column chart. */
  axisTitle?: string;
  /** think-cell's tick labels on the opposite side: "end" puts a column chart's value axis right of the plot. */
  axisSide?: "start" | "end";
  /** Number format of the secondary axis and the labels of its lines. */
  secondaryUnit?: UnitFormat;
  /** Set false to drop the secondary axis: its lines rejoin the primary axis (a 100% chart's float above). */
  secondaryAxis?: boolean;
  cagrArrows: CagrArrowSpec[];
  diffArrows: LevelDiffArrowSpec[];
  valueLine?: { value: number; label?: string; color?: string } | null;
  /** Value axis break: the range from..to is cut out of every bar that crosses it (not in 100% charts). */
  valueBreak?: ValueBreak | null;
  /** think-cell's Interpolate: a line runs straight across a blank cell instead of breaking. */
  interpolate?: boolean;
  /** Logarithmic value axis; think-cell keeps a stack of several series linear. */
  logScale?: boolean;
  /** Category axis breaks: a `//` mark on the baseline just before each named column. */
  categoryBreaks?: string[];
  datasheet?: Datasheet;
};

/** think-cell's stacked area chart: series named beside the last point, a value axis, no labels in the areas. */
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

/** The same data as shares: think-cell labels each area with its percentage at every point. */
export const DEFAULT_AREA_100_CHART: StackedColumnState = {
  ...DEFAULT_AREA_CHART,
  layout: "100%",
  segmentLabels: "percent",
  valueAxis: false,
};

/** A consulting-grade default: stacked AuM evolution with CAGR and difference arrows. */
export const DEFAULT_STACKED_COLUMN: StackedColumnState = {
  widthPt: 864,
  heightPt: 392,
  segmentLabels: "percent",
  showTotals: true,
  showConnectors: false,
  legendPosition: "top",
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
  legendPosition: "top",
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
  legendPosition: "top",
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
  legendPosition: "top",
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
