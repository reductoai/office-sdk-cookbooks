# agenda: Agenda

Best for: Table of contents and the chapter divider repeated before each section.

What it can show:

- Current chapter and its parents highlighted
- Collapsed subchapters
- One chapter list shared by every copy

## Fields

The spec is `{ kind: "agenda", state }`. `state` takes the fields of `AgendaState` and of `ChartCommon`. `chapters` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
/** A chapter line; level 0 is a chapter, 1 a subchapter, 2 a sub-subchapter. */
const AgendaChapter = z.strictObject({
  title: z.string(),
  level: z.number(),
  /** Split Agenda: this chapter opens a separate agenda, as for an appendix. */
  split: z.boolean().optional(),
  /** Crossed eye: left out of every agenda but its own slide's. */
  hidden: z.boolean().optional(),
});

const AgendaStyle = z.enum(["boxed", "flat", "plain"]);

const AgendaState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  chapters: z.array(AgendaChapter),
  /** The chapter this agenda slide opens; null shows a plain table of contents. */
  current: z.string().nullable(),
  /** On a table of contents (no current chapter), which split part it lists; 0 by default. */
  part: z.number().optional(),
  /** Agenda copies with the same id share one chapter list. */
  agendaId: z.string(),
  highlightColor: z.string(),
  fillColor: z.string(),
  /** Label font size in points (the master's 28pt body size by default). */
  fontSize: z.number().optional(),
  /** The master's level-1 bullet before each label; true by default. */
  bullets: z.boolean().optional(),
  /** The list's width in points, or "fit" for as wide as its longest label; the frame's width by default. */
  listWidth: z.union([z.number().positive(), z.literal("fit")]).optional(),
  /** The agenda style: filled bars, a bar on the current chapter only, or text only. */
  style: AgendaStyle.optional(),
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

The bundle exports this sample's state as `DEFAULT_AGENDA`. As a spec:

```json
{"kind":"agenda","state":{"widthPt":864,"heightPt":392,"agendaId":"agenda","current":null,"highlightColor":"#A61C1C","fillColor":"#E7E6E6","chapters":[{"title":"Executive summary","level":0},{"title":"Market","level":0},{"title":"Market growth","level":1},{"title":"Market structure","level":1},{"title":"Delivery plan","level":0},{"title":"Financials","level":0},{"title":"P&L bridge","level":1},{"title":"Sensitivities","level":1},{"title":"Competitive position","level":0},{"title":"Benchmark","level":1},{"title":"Portfolio priorities","level":1},{"title":"Next steps","level":0}]}}
```
