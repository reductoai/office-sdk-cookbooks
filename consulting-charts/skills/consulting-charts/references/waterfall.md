# waterfall: Stacked Waterfall (Bridge)

Best for: P&L bridges (Revenue -> Gross Margin -> EBIT), variance analysis, and cash flow walks.

What it can show:

- Horizontal bars with optional reverseRows, or vertical columns
- Subtotals & Totals
- Stacked step series
- Connectors
- Difference arrows (% or Δ)

## Fields

The spec is `{ kind: "waterfall", state }`. `state` takes the fields of `WaterfallState` and of `ChartCommon`. `series` and `columns` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
/** A reference line across the plot at `value`. */
const ValueLine = z.strictObject({
  value: z.number(),
  label: z.string().optional(),
  color: z.string().optional(),
});

/** A value-axis break: values from `from` to `to` share a short gap, so an outlier stays on the plot. */
const ValueBreak = z.strictObject({
  from: z.number(),
  to: z.number(),
  style: z.enum(["straight", "wiggle"]).optional(),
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

/** A series of a chart that only names and colours its series. */
const NamedSeries = z.strictObject({ name: z.string().regex(/\S/), color: z.string() });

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
const WaterfallColumn = z.discriminatedUnion("kind", [WaterfallStep, WaterfallTotal]);

const DiffArrow = z.strictObject({
  from: z.string(),
  to: z.string(),
  mode: z.enum(["percent", "delta"]),
  /** "level" (default) brackets the two levels; "total" bridges over the columns between them. */
  kind: z.enum(["level", "total"]).optional(),
  /** A reattached arrow end: a column's top or bottom instead of the level it ends at. */
  fromEnd: z.enum(["top", "bottom"]).optional(),
  toEnd: z.enum(["top", "bottom"]).optional(),
});

/** A CAGR arrow: the compound growth from one column's value to another's. */
const WaterfallCagr = z.strictObject({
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

const WaterfallState = z.strictObject({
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
```

## Sample

The bundle exports this sample's state as `DEFAULT_WATERFALL`. As a spec:

```json
{"kind":"waterfall","state":{"widthPt":864,"heightPt":392,"unitPrefix":"","unitSuffix":"","series":[{"name":"Product","color":"#64748B"},{"name":"Services","color":"#CBD5E1"}],"totalColor":"#2563EB","columns":[{"label":"B2B","kind":"step","values":[14,7]},{"label":"B2C","kind":"step","values":[20,9]},{"label":"Revenue","kind":"total"},{"label":"COGS","kind":"step","values":[-10,-5]},{"label":"Gross margin","kind":"total"},{"label":"SG&A","kind":"step","values":[-7,-5]},{"label":"EBIT","kind":"total"}],"arrows":[{"from":"Revenue","to":"Gross margin","mode":"percent"}]}}
```
