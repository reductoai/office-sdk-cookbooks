# pie: Pie / Doughnut

Best for: Shares of one total with few slices: mix, split of a sample, revenue by segment.

What it can show:

- Doughnut hole size (0 draws a pie)
- One slice pulled out
- Slice order: sheet order either way, ascending or descending
- Rotation
- Labels: percent, value or both; inside when they fit
- Category labels outside with leader lines, or a legend
- Title in the doughnut hole

## Fields

The spec is `{ kind: "pie", state }`. `state` takes the fields of `PieState` and of `ChartCommon`. `slices` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
const PieSlice = z.strictObject({
  label: z.string(),
  value: z.number().nonnegative(),
  color: z.string().optional(),
});

/** Slice order: sheet order either way round, or sorted clockwise. */
const PieOrder = z.enum(["sheet-cw", "sheet-ccw", "asc-cw", "desc-cw"]);

const PieState = z.strictObject({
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

The bundle exports this sample's state as `DEFAULT_PIE`. As a spec:

```json
{"kind":"pie","state":{"widthPt":416,"heightPt":300,"slices":[{"label":"Private insurance","value":62},{"label":"Medicare","value":14},{"label":"Medicaid","value":12},{"label":"Medicare Advantage","value":8},{"label":"Uninsured","value":4}],"holePct":50,"order":"sheet-cw","rotation":0,"labelContent":"percent","categories":"outside","title":"N = 52","colors":["#1E3A5F","#2E6F9E","#7CB4D8","#CBD5E1","#64748B","#94A3B8"]}}
```
