# table: Table

Best for: Player benchmarks, option scorecards and capability matrices next to the numbers.

What it can show:

- Auto-sized columns
- Harvey balls
- Checkboxes
- Inline bars
- Ruled header

## Fields

The spec is `{ kind: "table", state }`. `state` takes the fields of `TableState` and of `ChartCommon`. `columns` and `rows` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
const UnitFormat = z.strictObject({
  prefix: z.string().optional(),
  suffix: z.string().optional(),
  decimals: z.number().optional(),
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

/**
 * What a cell shows (its content type); `auto` reads each cell's value. `bullets` is one bullet per line, `rating`
 * a block arrow, `tick` a bare check mark, `logos` a logo placeholder per line, flowing left to right.
 */
const TableCellKind = z.enum(["text", "number", "harvey", "check", "bar", "bullets", "rating", "tick", "logos", "auto"]);

/** A cell's resolved type, after `auto` and per-cell overrides. */
const CellKind = TableCellKind.exclude(["auto"]);

const TableColumn = z.strictObject({
  header: z.string(),
  kind: TableCellKind,
  prefix: z.string().optional(),
  suffix: z.string().optional(),
  decimals: z.number().optional(),
  /**
   * A relative width (weights 3 and 1 give a column three times as wide); wins over the width from the content.
   * Once any column has one, a column without one counts as 1. A column never gets narrower than its longest word.
   */
  width: z.number().positive().optional(),
});

const TableValue = z.union([z.string(), z.number(), z.boolean(), z.null()]);

const TableState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /**
   * Label font size in points (14 by default), which symbols and bars scale with. `"fit"`
   * takes the largest size at which the table fills its frame with double-spaced rows.
   */
  fontSize: z.union([z.number(), z.literal("fit")]).optional(),
  /** A column whose header is empty joins the header of the column to its left: one bar, rule or chevron over both. */
  columns: z.array(TableColumn),
  /**
   * One entry per row, one value per column. A `harvey` cell takes a whole number of quarters, 0 to 4,
   * or a glyph ○◔◑◕●; a `check` or `tick` cell takes true or false; a `bar` cell takes a number; a `bullets` cell
   * one bullet per line; a `logos` cell one company name per line; a `rating` cell negative, medium-low, neutral, medium-high or positive. `**words**` in
   * text, bullets and row headers are bold.
   */
  rows: z.array(z.array(TableValue)),
  /** Harvey ball fill, tick colour, header rule, row header blocks and group bars. */
  accentColor: z.string(),
  barColor: z.string(),
  /** The first column: plain text, blocks filled with the accent (white bold text), or a light tint of it (bold text). */
  rowHeader: z.enum(["plain", "block", "tint"]).optional(),
  /** Column headers: bold text over a rule, grey bars, or a chain of a pentagon then chevrons after the first column. */
  header: z.enum(["rule", "bar", "chevron"]).optional(),
  /** Header bars over runs of columns. */
  groups: z.array(TableGroup).optional(),
  /** Lines between rows. */
  rules: z.enum(["solid", "dashed", "none"]).optional(),
  /** The rating legend under a table with a rating column (on by default). */
  legend: z.boolean().optional(),
  /** Per-cell number formats that win over the column's, keyed by the exported `cellKey(row label, header)`. */
  cellFormats: z.record(z.string(), UnitFormat).optional(),
  /** Per-cell types that win over the column's, keyed by the exported `cellKey(row label, header)`. */
  cellKinds: z.record(z.string(), CellKind).optional(),
  datasheet: Datasheet.optional(),
});
```

## Sample

The bundle exports this sample's state as `DEFAULT_TABLE`. As a spec:

```json
{"kind":"table","state":{"widthPt":864,"heightPt":392,"accentColor":"#000000","barColor":"#D9D9D9","columns":[{"header":"Player","kind":"text"},{"header":"Revenue (€m, 2024)","kind":"bar"},{"header":"Growth","kind":"number","suffix":"%","decimals":1},{"header":"Digital maturity","kind":"auto"},{"header":"Advisory","kind":"check"},{"header":"Cloud offering","kind":"check"}],"rows":[["Allfunds",612,8.4,"●",true,true],["Banca Generali",478,6.1,"◕",true,false],["Fineco",401,11.2,"●",false,true],["Mediolanum",356,4.3,"◑",true,false],["Azimut",289,3.7,"◑",true,false],["Moltiply",214,14.6,"◕",false,true],["Other players",198,1.2,"n/a","☐","☐"]]}}
```

## Pattern: Trends table

Best for: Market trends and what they mean for the business, each rated from negative to positive.

What it shows:

- Block row headers (rowHeader: block)
- Bulleted cells with **bold** words
- Rating arrows with a legend
- Bar column headers, dashed rules
- Column width weights

The bundle exports this pattern's state as `DEFAULT_TRENDS_TABLE`. As a spec:

```json
{"kind":"table","state":{"widthPt":864,"heightPt":392,"accentColor":"#000000","barColor":"#D9D9D9","rowHeader":"block","header":"bar","rules":"dashed","columns":[{"header":"","kind":"text","width":1},{"header":"Market trends","kind":"bullets","width":3},{"header":"Impact on store operations","kind":"bullets","width":2},{"header":"","kind":"rating","width":0.5}],"rows":[["Online grocery","Online share of grocery sales keeps rising, **about 2 points a year** to 2030\nRapid delivery grows fastest in **large cities**","**Back rooms turn into picking hubs** for online orders","medium-low"],["Private label","Own brands pass **40% of volume** as shoppers trade down\nPremium own-brand ranges win share from mid-tier brands","**Higher margin per basket**, but more supplier management","positive"],["Price sensitivity","Shoppers compare prices across **three or more chains** each month","Promotions lose effect; **everyday low prices** expected","negative"],["Fresh and local","Demand for **regional produce** rises in every age group\nShorter supply chains favour stores with own sourcing teams","More **store-level ordering** and waste control","medium-high"],["Store automation","Self-checkout and **electronic shelf labels** reach most large stores by 2028","Staff time shifts from tills to **service and replenishment**","positive"],["Energy costs","Energy stays at **twice its 2019 level** for refrigeration and lighting","Pressure on **small-format** profitability","neutral"]]}}
```

## Pattern: Tick matrix

Best for: Which players cover which steps or capabilities: a tick per covered cell.

What it shows:

- Chevron column headers (header: chevron)
- Group bars over runs of columns
- Ticks (tick cells)
- Tinted row headers (rowHeader: tint)

The bundle exports this pattern's state as `DEFAULT_TICK_MATRIX`. As a spec:

```json
{"kind":"table","state":{"widthPt":864,"heightPt":392,"accentColor":"#A61C1C","barColor":"#D9D9D9","rowHeader":"tint","header":"chevron","rules":"dashed","columns":[{"header":"Player","kind":"text","width":2},{"header":"First mile","kind":"tick","width":1},{"header":"Linehaul","kind":"tick","width":1},{"header":"Cross-dock","kind":"tick","width":1},{"header":"Warehousing","kind":"tick","width":1},{"header":"Last mile","kind":"tick","width":1},{"header":"Returns","kind":"tick","width":1},{"header":"Customs","kind":"tick","width":1}],"groups":[{"label":"Network services","from":"First mile","to":"Cross-dock"},{"label":"Contract logistics","from":"Warehousing","to":"Customs"}],"rows":[["Harbourline Logistics",true,true,true,true,true,true,true],["Nordvik Freight",true,true,true,false,false,false,true],["Cobalt Parcel",false,false,true,false,true,true,false],["Tern Supply Chain",false,false,false,true,true,true,false],["Meridian 3PL",false,true,false,true,false,true,true],["Regional hauliers",true,true,false,false,true,false,false]]}}
```
