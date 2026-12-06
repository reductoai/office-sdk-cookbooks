# tornado: Tornado / Butterfly

Best for: Valuation/EBITDA sensitivity analysis (tornado) or head-to-head factor comparisons (butterfly).

What it can show:

- Zero/base spine
- Auto-sort by swing
- Total swing column
- Direct labels

## Fields

The spec is `{ kind: "tornado", state }`. `state` takes the fields of `TornadoState` and of `ChartCommon`. `rows` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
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

const TornadoRow = z.strictObject({
  label: z.string(),
  /** Left-extending value (for tornado: negative or magnitude of downside; for butterfly: Series A >= 0). */
  left: z.number(),
  /** Right-extending value (for tornado: upside >= 0; for butterfly: Series B >= 0). */
  right: z.number(),
});

const TornadoState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /** Label font size in points; 14 by default. */
  fontSize: z.number().optional(),
  /** `"tornado"` = sensitivity swing around a center spine; `"butterfly"` = opposing comparison with centered labels. */
  mode: z.enum(["tornado", "butterfly"]),
  /** Sort rows descending by total swing (default true for tornado, false for butterfly). */
  sortBySwing: z.boolean().optional(),
  /** Optional base-case label shown at the top of the zero spine (e.g. "Base EBITDA: $42M"). */
  baseLabel: z.string().optional(),
  /** The base case: when set, each row's left and right are outcomes, drawn as swings from it and labelled as values. */
  base: z.number().optional(),
  leftSeries: NamedSeries,
  rightSeries: NamedSeries,
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  decimals: z.number().optional(),
  rows: z.array(TornadoRow),
  /** false: the datasheet runs factors along row 1; by default they run down column A. */
  transposed: z.boolean().optional(),
  datasheet: Datasheet.optional(),
});
```

## Sample

The bundle exports this sample's state as `DEFAULT_TORNADO`. As a spec:

```json
{"kind":"tornado","state":{"widthPt":864,"heightPt":392,"mode":"tornado","sortBySwing":true,"baseLabel":"Base EBITDA: $42.0M","leftSeries":{"name":"Downside (-10% driver)","color":"#B91C1C"},"rightSeries":{"name":"Upside (+10% driver)","color":"#1E3A5F"},"unitPrefix":"$","unitSuffix":"M","decimals":1,"rows":[{"label":"Enterprise ASP","left":-8.4,"right":9.2},{"label":"Net Dollar Retention","left":-6.8,"right":7.5},{"label":"Cloud Hosting Cost","left":-4.2,"right":3.9},{"label":"Sales Rep Ramp Time","left":-3.5,"right":2.8},{"label":"FX (EUR / USD)","left":-2.1,"right":2.3},{"label":"Support Headcount","left":-1.6,"right":1.4}]}}
```
