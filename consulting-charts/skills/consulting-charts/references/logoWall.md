# logoWall: Logo wall

Best for: The players of a market as a wall of company logos sorted into groups; a placeholder per logo, named after it, for real logos later.

What it can show:

- Groups side by side under header bars (layout: columns) or stacked beside label blocks (layout: rows)
- One placeholder size and one name size for the whole wall
- perRow: logos per row in every group (automatic by default)
- highlight: names drawn with an accent border and bold text

## Fields

The spec is `{ kind: "logoWall", state }`. `state` takes the fields of `LogoWallState` and of `ChartCommon`. `groups` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
/** A group of players on the wall: its label and its logos, by company name. */
const LogoGroup = z.strictObject({
  label: z.string(),
  logos: z.array(z.string()),
});

const LogoWallState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /** One group with an empty label is a plain wall. */
  groups: z.array(LogoGroup),
  /** Groups side by side under header bars, or stacked with their labels in blocks at the left. */
  layout: z.enum(["columns", "rows"]),
  /** Logos per row in every group; by default each group takes the count that gives the largest placeholders. */
  perRow: z.number().optional(),
  /** Logos drawn with an accent border and bold names. */
  highlight: z.array(z.string()),
  /** The highlight border. */
  accentColor: z.string(),
  /** Label font size in points (14 by default); names take at most this size. */
  fontSize: z.number().optional(),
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

The bundle exports this sample's state as `DEFAULT_LOGO_WALL`. As a spec:

```json
{"kind":"logoWall","state":{"widthPt":864,"heightPt":392,"layout":"columns","accentColor":"#A61C1C","highlight":["Kestrel Group"],"groups":[{"label":"Platforms","logos":["Corvane Systems","Bluefen","Altamira Cloud","Quillbridge","Novaterra","Peregrine Labs"]},{"label":"Integrators","logos":["Hollis & Brandt","Tidewater Partners","Kestrel Group","Marlowe Digital","Osprey Consulting"]},{"label":"Specialists","logos":["Fenwick Analytics","Larchmont","Vireo Data","Ashgrove"]},{"label":"New entrants","logos":["Lumora","Brightkeel","Sablewood","Tessellate AI","Driftline","Orinoco Pay","Halcyon Ledger","Ferro & Finch"]}]}}
```
