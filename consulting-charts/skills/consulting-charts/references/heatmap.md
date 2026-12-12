# heatmap: Heatmap

Best for: Compare values across a matrix using a shared color scale.

What it can show:

- Rows of values by column, optional [min, max] domain

## Fields

The spec is `{ kind: "heatmap", state }`. `state` takes the fields of `HeatmapState` and of `ChartCommon`. `columns` and `rows` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
/** Geometry shared by analytical charts. All sizes are in slide points. */
const Size = z.strictObject({
  widthPt: z.number().positive(),
  heightPt: z.number().positive(),
  fontSize: z.number().positive().optional(),
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  decimals: z.number().int().min(0).max(10).optional(),
  colors: z.array(z.string()).min(1).optional(),
});

const Row = z.strictObject({
  label: z.string().trim().min(1),
  values: z.array(z.number()).min(1),
  color: z.string().optional(),
});

const Matrix = Size.extend({ columns: z.array(z.string().min(1)).min(1), rows: z.array(Row).min(1) });

const HeatmapState = Matrix.extend({ domain: z.tuple([z.number(), z.number()]).optional() });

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

The bundle exports this sample's state as `DEFAULT_HEATMAP`. As a spec:

```json
{"kind":"heatmap","state":{"widthPt":620,"heightPt":320,"columns":["Q1","Q2","Q3","Q4"],"rows":[{"label":"East","values":[12,17,19,24]},{"label":"West","values":[20,16,21,16]},{"label":"North","values":[15,13,14,20]}]}}
```

More sample states of this kind, also exported: `DEFAULT_BUMP`, `DEFAULT_SMALL_MULTIPLES`.
