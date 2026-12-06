# processFlow: Process Flow

Best for: Project phases, value chains and workplans: a pentagon and chevrons over a table of text boxes.

What it can show:

- Numbered steps
- Group bars spanning steps (phases, workstreams)
- Row titles (what / how / who)
- Current step highlighted, others muted
- Row or column striping
- Text boxes that span steps, with their own fill

## Fields

The spec is `{ kind: "processFlow", state }`. `state` takes the fields of `ProcessFlowState` and of `ChartCommon`. `steps` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
/** A bar over a run of columns, such as a phase or a workstream; `from` and `to` name its end columns. */
const SpanGroup = z.strictObject({
  label: z.string(),
  from: z.string(),
  to: z.string(),
  color: z.string().optional(),
});

/** A pentagon or chevron heading one column of the flow. */
const ProcessStep = z.strictObject({ label: z.string(), color: z.string().optional() });

/** A row of text boxes under the steps; `title` fills the row title column. */
const ProcessRow = z.strictObject({ title: z.string(), cells: z.array(z.string()) });

/** A bar above the steps that spans a run of them, such as a phase or a workstream. */
const ProcessGroup = SpanGroup;

/** A label left of a run of rows, such as core processes or support activities; `from` and `to` are row titles. */
const ProcessRowGroup = z.strictObject({ label: z.string(), from: z.string(), to: z.string() });

const CellFill = z.enum(["none", "accent", "tint", "grey"]);

/** One text box over a run of steps in a row, with its own fill; it shows the `from` cell's text. */
const ProcessCell = z.strictObject({
  row: z.string(),
  from: z.string(),
  to: z.string(),
  fill: CellFill.optional(),
  bold: z.boolean().optional(),
});

const ProcessFlowState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  steps: z.array(ProcessStep),
  rows: z.array(ProcessRow),
  groups: z.array(ProcessGroup),
  /** The step in focus: drawn solid, the others tinted. null tints every step. */
  current: z.string().nullable(),
  numbered: z.boolean(),
  showRowTitles: z.boolean(),
  striping: z.enum(["none", "rows", "columns"]),
  stepColor: z.string(),
  groupColor: z.string(),
  /** Text boxes that span steps or have their own fill; the other cells are plain, one per step. */
  cells: z.array(ProcessCell).optional(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  /** Labels set on end left of runs of rows, with a bracket; `from` and `to` are row titles. */
  rowGroups: z.array(ProcessRowGroup).optional(),
  /** What accent-filled cells mean: a square in the accent and this text under the flow. */
  legend: z.string().optional(),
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

The bundle exports this sample's state as `DEFAULT_PROCESS_FLOW`. As a spec:

```json
{"kind":"processFlow","state":{"widthPt":864,"heightPt":392,"numbered":true,"showRowTitles":true,"striping":"none","current":null,"stepColor":"#A61C1C","groupColor":"#7F1D1D","steps":[{"label":"Diagnose"},{"label":"Design"},{"label":"Pilot"},{"label":"Roll out"},{"label":"Sustain"}],"groups":[{"label":"Operating model transformation","from":"Diagnose","to":"Sustain"},{"label":"Phase 1: Strategy","from":"Diagnose","to":"Design"},{"label":"Phase 2: Implementation","from":"Pilot","to":"Sustain"}],"rows":[{"title":"Objectives","cells":["Build a fact base on cost, service levels and pain points across all regions","Define the target operating model and a business case the board can sign off","Prove the new model works in two regions before committing to scale","Move every region onto the new model in three waves with no service dip","Lock in the savings and hand ownership to line management"]},{"title":"Key activities","cells":["60+ interviews, data room build, cost and KPI benchmarks against 8 peers","Design workshops with process owners; org, process and IT blueprints","Agile sprints with weekly steering; daily issue log and quick fixes","Wave plans, change agent network, training and cut-over playbooks","Performance dialogues, quarterly reviews, continuous improvement cells"]},{"title":"Deliverables","cells":["Baseline report and opportunity map","Target operating model and signed business case","Pilot results and go / no-go decision","All regions live on the new model","KPI dashboard and handover pack"]},{"title":"Owners","cells":["Core team","Core team, process owners","Pilot region leads","Regional MDs","Line management"]},{"title":"Timing","cells":["Weeks 1–6","Weeks 7–12","Months 4–6","Months 7–15","Month 16 onwards"]}]}}
```

## Pattern: Value chain

Best for: A value chain: steps under phase groups, core processes as boxes, support activities spanning all steps.

What it shows:

- Row groups: labels on end with a bracket
- Accent-filled boxes and a legend saying what they mean
- Empty cells draw no box
- Rows that span every step

The bundle exports this pattern's state as `DEFAULT_VALUE_CHAIN`. As a spec:

```json
{"kind":"processFlow","state":{"widthPt":864,"heightPt":392,"numbered":false,"showRowTitles":false,"striping":"none","current":null,"stepColor":"#1F4E79","groupColor":"#1F4E79","steps":[{"label":"Design"},{"label":"Sourcing"},{"label":"Production"},{"label":"Distribution"},{"label":"Retail"},{"label":"After-sales"}],"groups":[{"label":"Develop","from":"Design","to":"Sourcing"},{"label":"Make","from":"Production","to":"Distribution"},{"label":"Sell","from":"Retail","to":"After-sales"}],"rows":[{"title":"Plan","cells":["Trend scouting and **seasonal ranges**","Supplier scorecards","Capacity planning","Network design","Store clustering","Returns forecasting"]},{"title":"Execute","cells":["Sampling and fit tests","Fabric buying","Cut, sew and finish in **own plants**","Regional hubs and cross-docks","Stores, web shop and marketplaces",""]},{"title":"Control","cells":["Range reviews","Audits for labour and quality","Yield and defect tracking","On-time delivery","Sell-through and markdowns","Repair and resale programme"]},{"title":"Brand and marketing","cells":["Brand and marketing","","","","",""]},{"title":"IT and data platforms","cells":["IT and data platforms","","","","",""]},{"title":"People and skills","cells":["People and skills","","","","",""]},{"title":"Finance and procurement","cells":["Finance and procurement","","","","",""]}],"cells":[{"row":"Plan","from":"Design","to":"Design","fill":"tint"},{"row":"Plan","from":"Sourcing","to":"Sourcing","fill":"tint"},{"row":"Plan","from":"Production","to":"Production","fill":"tint"},{"row":"Plan","from":"Distribution","to":"Distribution","fill":"tint"},{"row":"Plan","from":"Retail","to":"Retail","fill":"accent"},{"row":"Plan","from":"After-sales","to":"After-sales","fill":"tint"},{"row":"Execute","from":"Design","to":"Design","fill":"tint"},{"row":"Execute","from":"Sourcing","to":"Sourcing","fill":"tint"},{"row":"Execute","from":"Production","to":"Production","fill":"accent"},{"row":"Execute","from":"Distribution","to":"Distribution","fill":"tint"},{"row":"Execute","from":"Retail","to":"Retail","fill":"tint"},{"row":"Execute","from":"After-sales","to":"After-sales","fill":"tint"},{"row":"Control","from":"Design","to":"Design","fill":"tint"},{"row":"Control","from":"Sourcing","to":"Sourcing","fill":"tint"},{"row":"Control","from":"Production","to":"Production","fill":"tint"},{"row":"Control","from":"Distribution","to":"Distribution","fill":"tint"},{"row":"Control","from":"Retail","to":"Retail","fill":"tint"},{"row":"Control","from":"After-sales","to":"After-sales","fill":"tint"},{"row":"Brand and marketing","from":"Design","to":"After-sales","fill":"grey"},{"row":"IT and data platforms","from":"Design","to":"After-sales","fill":"grey"},{"row":"People and skills","from":"Design","to":"After-sales","fill":"grey"},{"row":"Finance and procurement","from":"Design","to":"After-sales","fill":"grey"}],"rowGroups":[{"label":"Core processes","from":"Plan","to":"Control"},{"label":"Support activities","from":"Brand and marketing","to":"Finance and procurement"}],"legend":"Where the plan concentrates investment"}}
```
