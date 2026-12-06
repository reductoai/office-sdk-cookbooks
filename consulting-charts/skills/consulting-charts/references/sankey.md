# sankey: Sankey Flow

Best for: Income statement flows, customer funnel attribution, and capital/energy allocation.

What it can show:

- Native Bézier flow ribbons
- Multi-stage node totals
- Auto-colored links

## Fields

The spec is `{ kind: "sankey", state }`. `state` takes the fields of `SankeyState` and of `ChartCommon`. `links` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
const SankeyLink = z.strictObject({
  source: z.string(),
  target: z.string(),
  value: z.number().positive(),
});

const SankeyState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  nodeColors: z.record(z.string(), z.string()).optional(),
  /** Colours for nodes without a nodeColors entry, in order of first appearance. */
  colors: z.array(z.string()).optional(),
  links: z.array(SankeyLink),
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

The bundle exports this sample's state as `DEFAULT_SANKEY`. As a spec:

```json
{"kind":"sankey","state":{"widthPt":864,"heightPt":392,"unitPrefix":"$","unitSuffix":"B","links":[{"source":"Cloud","target":"Total Revenue","value":68},{"source":"Licenses","target":"Total Revenue","value":32},{"source":"Services","target":"Total Revenue","value":20},{"source":"Total Revenue","target":"Gross Profit","value":86},{"source":"Total Revenue","target":"COGS","value":34},{"source":"Gross Profit","target":"Operating Profit","value":28},{"source":"Gross Profit","target":"R&D","value":22},{"source":"Gross Profit","target":"Sales & Mktg","value":26},{"source":"Gross Profit","target":"G&A","value":10}]}}
```
