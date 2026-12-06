# symbol: Harvey Ball / Checkbox

Best for: A rating or yes / no mark placed next to text, outside a table.

What it can show:

- Harvey ball fill in quarters (0 to 1)
- Checkbox: tick, cross or empty
- Font Size sets the diameter; the frame never scales it

## Fields

The spec is `{ kind: "symbol", state }`. `state` takes the fields of `SymbolState` and of `ChartCommon`. `kind` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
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

const SymbolKind = z.enum(["harvey", "check"]);

/** A checkbox: a tick, a cross, or an empty box. */
const CheckMark = z.enum(["check", "cross", "empty"]);

/** A standalone Harvey ball or checkbox element. */
const SymbolState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  kind: SymbolKind,
  /** The Harvey ball's filled share, 0 to 1, in quarter steps. */
  fill: z.number().min(0).max(1),
  mark: CheckMark,
  /** The Harvey ball's fill and outline. */
  color: z.string(),
  /** The symbol's diameter, set by the font size; the frame never scales it. */
  sizePt: z.number().optional(),
});
```

## Sample

The bundle exports this sample's state as `DEFAULT_HARVEY_BALL`. As a spec:

```json
{"kind":"symbol","state":{"widthPt":18,"heightPt":18,"kind":"harvey","fill":0.5,"mark":"check","color":"#000000"}}
```
