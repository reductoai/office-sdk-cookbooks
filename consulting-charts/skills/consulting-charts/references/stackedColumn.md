# stackedColumn: Column / Bar / Line / Area / Combination

Best for: Time-series evolution, revenue mix, side-by-side comparisons (clustered), ranked players (bar, sorted), price curves (line), mix over time (area: area true, stacked or 100%), revenue with margin (combination) and valuation ranges (football field: bar orientation, line series, errorBars).

What it can show:

- series[].type: column | line | net | table; axis: primary | secondary; marker; smooth; lineStyle; labels
- errorBars: [{ from, to, weight }] between two series
- orientation: column | bar
- dateAxis projects ISO dates by elapsed time on lines. averageLines recompute on edits and accept series and weightBy.
- area: true draws the stacked or 100% layout as areas
- layout: stacked | 100% | clustered
- categoryOrder: sheet | reverse | descending | ascending
- segmentOrder: sheet | reverse
- Series labels in place of a legend
- CAGR arrows
- Delta/level difference arrows
- Segment % / value labels
- Totals
- Connectors
- Value line
- Managed legend

## Fields

The spec is `{ kind: "stackedColumn", state }`. `state` takes the fields of `StackedColumnState` and of `ChartCommon`. `series` and `columns` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
/** A reference line across the plot at `value`. */
const ValueLine = z.strictObject({
  value: z.number(),
  label: z.string().optional(),
  color: z.string().optional(),
});

const ReferenceLine = ValueLine.extend({
  axis: z.enum(["primary", "secondary"]).optional(),
  extend: z.boolean().optional(),
});

const AverageLine = z.strictObject({
  series: z.string().min(1).optional(),
  weightBy: z.string().min(1).optional(),
  label: z.string().optional(),
  color: z.string().optional(),
});

const Callout = z.strictObject({
  category: z.string().regex(/\S/),
  series: z.string().regex(/\S/),
  text: z.string().regex(/\S/),
  color: z.string().optional(),
});

/** A value-axis break: values from `from` to `to` share a short gap, so an outlier stays on the plot. */
const ValueBreak = z.strictObject({
  from: z.number(),
  to: z.number(),
  style: z.enum(["straight", "wiggle"]).optional(),
});

// The series records live here, not in lines.ts, which imports this file: a schema is a value, so the cycle would
// read one before it is defined. lines.ts re-exports them.
const MarkerShape = z.enum(["none", "circle", "square", "diamond", "triangle"]);

const LineStyle = z.enum(["solid", "dash", "none"]);

const PointLabels = z.enum(["none", "all", "last"]);

const UnitFormat = z.strictObject({
  prefix: z.string().optional(),
  suffix: z.string().optional(),
  decimals: z.number().optional(),
});

/** A datasheet series, drawn as columns or as a line. */
const SeriesSpec = z.strictObject({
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

/** Error bars: at each category, a bar that spans two series' points (football field charts). */
const ErrorBarSpec = z.strictObject({
  from: z.string(),
  to: z.string(),
  color: z.string().optional(),
  weight: z.number().optional(),
  /** False draws a plain dumbbell connector and keeps both series in the legend. */
  caps: z.boolean().optional(),
});

const StackedColumnCategory = z.strictObject({
  label: z.string().regex(/\S/),
  /** A null is a blank cell: no column segment, and a gap in a line. */
  values: z.array(z.number().nullable()),
  /** The 100%= cell: the absolute value a 100% column's full height stands for. */
  hundred: z.number().optional(),
});

const CagrArrowSpec = z.strictObject({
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

const LevelDiffArrowSpec = z.strictObject({
  from: z.string(),
  to: z.string(),
  mode: z.enum(["percent", "delta"]),
  caption: z.string().optional(),
  /** In a clustered chart, the series whose bars the arrow joins (default: the first). */
  series: z.string().optional(),
});

/** The column chart family: one datasheet, drawn stacked, 100% stacked or clustered. */
const ChartLayout = z.enum(["stacked", "100%", "clustered"]);

/** A bar chart is a column chart turned on its side: categories run down, values run right. */
const ChartOrientation = z.enum(["column", "bar"]);

/** The order of segments within a stack (or bars within a cluster). */
const SegmentOrder = z.enum(["sheet", "reverse"]);

/** The order of categories along the axis; the extent orders sort by each category's total. */
const CategoryOrder = z.enum(["sheet", "reverse", "descending", "ascending"]);

const StackedColumnState = z.strictObject({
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

/** Per-label edits: typed-over text, removed labels, a cell's own number format, and moved labels. */
const LabelOverride = z.strictObject({
  /** The series name, or "total" for a column total; omitted on charts with one value per category. */
  series: z.string().optional(),
  category: z.string(),
  /** Which label: a value (default) or the category's caption under the axis. */
  on: z.enum(["value", "category"]).optional(),
  /** Manual text in place of the linked value, shown until restored. */
  text: z.string().optional(),
  /** Remove the label (Delete on one label). */
  hidden: z.boolean().optional(),
  /** Number format of this cell only. */
  decimals: z.number().optional(),
  prefix: z.string().optional(),
  suffix: z.string().optional(),
  /** Manual offset in points from the automatic position. */
  dx: z.number().optional(),
  dy: z.number().optional(),
  /** Draw a leader line from the label back to its automatic spot. */
  leader: z.boolean().optional(),
  /** A segment label dragged outside its column: above its top or below its bottom, with a short leader. */
  placement: z.enum(["above", "below"]).optional(),
});

/** The block the chart reads, 0-based and inclusive, with its header in row `r1`. */
const SheetRange = z.strictObject({
  sheet: z.number(),
  r1: z.number(),
  c1: z.number(),
  r2: z.number(),
  c2: z.number(),
});

/** The chart's block in its workbook; `id` names a copy in browser storage from before decks carried the workbook. */
const Datasheet = z.strictObject({ id: z.string().optional(), range: SheetRange });

/** Fields every chart state takes besides its own. */
const ChartCommon = z.strictObject({
  /**
   * The BCP 47 locale of every number and date the chart prints, such as "en-GB", "de-DE" or "fr-FR". Numbers take
   * its decimal mark and thousands grouping ("1,234.5" in en-US, "1.234,5" in de-DE, "1 234,5" in fr-FR) around the
   * chart's own prefix and suffix; dates, a Gantt's milestone, bar, today and date line captions, show the day and
   * abbreviated month name ("1 Mar" in en-GB, "Mar 1" in en-US, with the year only when the timeline spans more
   * than one) and its calendar's month names. Default "en-US".
   */
  locale: z.string().optional(),
  /** Group thousands as the locale does ("12,345"); false prints "12345". Default true. */
  grouping: z.boolean().optional(),
});
```

## Sample

The bundle exports this sample's state as `DEFAULT_STACKED_COLUMN`. As a spec:

```json
{"kind":"stackedColumn","state":{"widthPt":864,"heightPt":392,"segmentLabels":"percent","showTotals":true,"showConnectors":false,"legendLayout":"grid2","gapWidth":75,"unitPrefix":"€","unitSuffix":"tn","decimals":1,"series":[{"name":"Open-end investment funds","color":"#E06666"},{"name":"Closed-end investment funds","color":"#D1D5DB"},{"name":"Individual ptf mgmt – institutional","color":"#4B5563"},{"name":"Individual ptf mgmt – retail","color":"#A61C1C"}],"columns":[{"label":"2019","values":[1.06,0.07,1.03,0.14]},{"label":"2020","values":[1.13,0.07,1.08,0.12]},{"label":"2021","values":[1.27,0.08,1.09,0.16]},{"label":"2022","values":[1.08,0.09,0.9,0.15]},{"label":"2023","values":[1.13,0.09,0.92,0.16]},{"label":"2024","values":[1.28,0.08,1,0.15]}],"cagrArrows":[{"from":"2019","to":"2024","caption":"CAGR"}],"diffArrows":[{"from":"2023","to":"2024","mode":"percent","caption":"Delta"}],"valueLine":null}}
```

More sample states of this kind, also exported: `DEFAULT_AREA_100_CHART`, `DEFAULT_AREA_CHART`, `DEFAULT_CLUSTERED_COLUMN`, `DEFAULT_COMBO_CHART`, `DEFAULT_FOOTBALL_FIELD`, `DEFAULT_LINE_CHART`, `DEFAULT_STACKED_BAR`.
