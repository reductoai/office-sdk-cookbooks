# gantt: Gantt / Project Timeline

Best for: Transformation roadmaps, M&A integration plans, and executive milestone tracking.

What it can show:

- Quarter/Month header
- Workstream bands
- Phase bars with % progress
- Milestones
- Today line
- Owner column
- Harvey Balls

## Fields

The spec is `{ kind: "gantt", state }`. `state` takes the fields of `GanttState` and of `ChartCommon`. `rows` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
/** Gantt items: bar, milestone, summary bar, process arrow and bracket; "none" leaves the row with just its label. */
const GanttRowKind = z.enum(["bar", "milestone", "summary", "arrow", "bracket", "none"]);

/** One item on a row's timeline; a row holds one item and may hold more. */
const GanttItem = z.strictObject({
  kind: GanttRowKind,
  /** ISO date `YYYY-MM-DD` (ignored for "none"). */
  start: z.string(),
  /** ISO date `YYYY-MM-DD` (defaults to `start` for milestones). */
  end: z.string().optional(),
  /** Optional bar label override (defaults to `task` or formatted date for milestones). */
  barLabel: z.string().optional(),
  /** Whether the item shows its date or date range: on by default for milestones and brackets. */
  dates: z.boolean().optional(),
  /** A bracket's look: a square bracket with a pointer (default), or a curly brace. */
  bracketStyle: z.enum(["square", "curly"]).optional(),
  /** A bar's look: solid fill (default) or a dashed outline with a white fill. */
  style: z.enum(["solid", "dashed"]).optional(),
  /** Optional color override for this item. */
  color: z.string().optional(),
  /** Edges pinned to another item's edge (`row:N:K|start`, or `Task|end` for a task name no other row has); they follow it. */
  anchor: z.strictObject({ start: z.string().optional(), end: z.string().optional() }).optional(),
});

const GanttRow = GanttItem.extend({
  /** Workstream / phase group name. Adjacent rows with the same workstream share a header. */
  workstream: z.string(),
  task: z.string(),
  /** Further items drawn on the same row, after the row's own item. */
  items: z.array(GanttItem).optional(),
  /** A thin separator rule under this row (Add Separator). */
  separator: z.boolean().optional(),
  /** Optional completion fraction `0..1` (drawn as progress fill + Harvey ball). */
  progress: z.number().min(0).max(1).optional(),
  /** Optional owner / accountable team shown in the right-hand column. */
  owner: z.string().optional(),
});

/** A shaded date range; `bracket` adds a bracket with its dates under the chart, or on the first row with "top". */
const GanttShade = z.strictObject({
  start: z.string(),
  end: z.string(),
  color: z.string().optional(),
  bracket: z.union([z.boolean(), z.literal("top")]).optional(),
});

const GanttScaleUnit = z.enum(["year", "quarter", "month", "week"]);

/** First day of a calendar week: Sunday with US week numbers (a US locale) or Monday with ISO weeks. */
const GanttWeekStart = z.enum(["sunday", "monday"]);

const GanttState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  /** Optional explicit timeline bounds (`YYYY-MM-DD`); auto-derived from rows if omitted. */
  rangeStart: z.string().optional(),
  rangeEnd: z.string().optional(),
  /** Optional vertical "Today" reference date (`YYYY-MM-DD`). */
  today: z.string().optional(),
  /** Dashed date lines over the body; `label` (or true for the date) adds a pointer and caption. */
  dateLines: z
    .array(
      z.strictObject({
        date: z.string(),
        label: z.union([z.string(), z.literal(true)]).optional(),
        color: z.string().optional(),
      }),
    )
    .optional(),
  /** The calendar rows, top to bottom, in place of the automatic choice. */
  scale: z.array(GanttScaleUnit).optional(),
  weekStart: GanttWeekStart.optional(),
  todayLabel: z.string().optional(),
  /** Show the right-hand Owner column (default true if any row has an owner). */
  showOwner: z.boolean().optional(),
  /** One Responsible label over several rows, drawn with a vertical bracket; rows named by task. */
  ownerBrackets: z
    .array(z.strictObject({ from: z.string(), to: z.string(), label: z.string() }))
    .optional(),
  /** Show the right-hand Harvey Ball status column (default true if any row has progress). */
  showHarveyBalls: z.boolean().optional(),
  accentColor: z.string(),
  summaryColor: z.string(),
  milestoneColor: z.string(),
  rows: z.array(GanttRow),
  /** Shaded date ranges (holidays, freeze periods) behind every row; ISO dates, end inclusive. */
  shading: z.array(GanttShade).optional(),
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

The bundle exports this sample's state as `DEFAULT_GANTT`. As a spec:

```json
{"kind":"gantt","state":{"widthPt":864,"heightPt":392,"rangeStart":"2026-01-01","rangeEnd":"2026-09-30","today":"2026-04-15","todayLabel":"Today","showOwner":true,"showHarveyBalls":true,"accentColor":"#000000","summaryColor":"#000000","milestoneColor":"#000000","shading":[{"start":"2026-08-03","end":"2026-08-21"}],"rows":[{"workstream":"1. Discovery & Diligence","task":"Commercial & tech diligence","kind":"bar","start":"2026-01-05","end":"2026-02-28","progress":1,"owner":"Strategy"},{"workstream":"1. Discovery & Diligence","task":"Investment committee sign-off","kind":"milestone","start":"2026-03-05","progress":1,"owner":"IC / CFO"},{"workstream":"2. Core Platform Build","task":"Data pipeline & API contract","kind":"bar","start":"2026-02-15","end":"2026-05-15","dates":true,"progress":0.75,"owner":"Platform"},{"workstream":"2. Core Platform Build","task":"Enterprise security & SOC2","kind":"arrow","start":"2026-04-01","end":"2026-06-30","progress":0.5,"owner":"SecOps"},{"workstream":"2. Core Platform Build","task":"Pilot release (3 design partners)","kind":"milestone","start":"2026-06-20","progress":0.25,"owner":"Product"},{"workstream":"3. Go-to-Market & Rollout","task":"Sales enablement & pricing","kind":"bar","start":"2026-06-01","end":"2026-08-15","progress":0.25,"owner":"RevOps"},{"workstream":"3. Go-to-Market & Rollout","task":"General availability launch","kind":"milestone","start":"2026-09-10","progress":0,"owner":"GTM"}]}}
```
