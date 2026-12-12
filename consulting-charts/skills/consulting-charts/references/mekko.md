# mekko: Marimekko (Mekko)

Best for: 2D market sizing (region width × product mix height) and competitive share maps.

What it can show:

- Proportional column widths
- Ridge outline, gridlines and unit-axis maximum, mean or weighted mean
- Segment % & absolute labels
- Share span bracket

## Fields

The spec is `{ kind: "mekko", state }`. `state` takes the fields of `MekkoState` and of `ChartCommon`. `series` and `columns` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
const MekkoColumn = z.strictObject({
  label: z.string().regex(/\S/),
  /** One value per series, in the data's own units: on the percent axis a column is as wide as their total. */
  values: z.array(z.number().nonnegative()),
  /** Column width on a unit axis (`axis: "unit"`), the column total when unset. The percent axis ignores it. */
  width: z.number().optional(),
  /** The category's 100%= value: % cells stand for that share of it. */
  hundred: z.number().optional(),
});

const MekkoOther = z.strictObject({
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

const MekkoState = z.strictObject({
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
```

## Sample

The bundle exports this sample's state as `DEFAULT_MEKKO`. As a spec:

```json
{"kind":"mekko","state":{"widthPt":864,"heightPt":392,"unitPrefix":"$","unitSuffix":"B","series":[{"name":"Enterprise","color":"#1E3A5F"},{"name":"Mid-Market","color":"#2E6F9E"},{"name":"SMB","color":"#7CB4D8"},{"name":"Self-Serve","color":"#CBD5E1"}],"columns":[{"label":"North America","values":[26,14,8,4]},{"label":"EMEA","values":[13,10,6,3]},{"label":"APAC","values":[6,7,6,5]},{"label":"LATAM","values":[2,3,4,3]}],"bracket":{"from":0,"to":1}}}
```
