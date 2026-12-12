---
name: consulting-charts
description: Adds consulting-style charts to PowerPoint decks from a Node script, on top of `@reductoai/pptx`, with no editor or browser. One spec per chart gives editable PowerPoint shapes with the labels, totals, legends and arrows laid out. Covers waterfall (bridge), stacked, clustered and 100% column and bar, line, area, combination, Marimekko, pie and doughnut, bubble matrix and scatter, Gantt, tornado, Sankey, tables with Harvey balls and checkboxes, agenda and process flow. Use it whenever a slide made or edited with `@reductoai/pptx` needs a chart, a data table or a timeline, or when asked to build a business, strategy or board deck from data in code, even if the user only says "add a chart" or "make slides from these numbers". Also use it to read or change such a chart in an existing deck.
---

# Consulting charts for `@reductoai/pptx`

You describe a chart as a spec, `{ kind, state }`, and one call draws it on a slide as ordinary PowerPoint shapes
that stay editable. The layout is automatic: you give data, options and the box the chart fills, never positions
inside it. Labels are placed so they don't overlap, and a label that cannot fit is left out, not squeezed in.

## Setup

1. The project needs `@reductoai/pptx` installed and `REDUCTO_API_KEY` in the environment. Without the key the first
   deck you open fails with `REDUCTO_LICENSE_UNREACHABLE`. If either is missing, ask the user; the package installs
   from `npm.reducto.ai` with their `REDUCTO_NPM_TOKEN`.
2. Copy [scripts/consulting-charts.js](scripts/consulting-charts.js) into the project, next to the script you write.
   It imports `@reductoai/pptx`, so Node has to find that package from where the file sits: importing it straight
   from this skill folder fails.
3. Write an ES module (`.mjs`) and run it with Node.

Don't read `consulting-charts.js`: it is a 630 KB bundle. The references below are its documentation, and its
errors tell you what to fix.

## Add a chart to a deck you already have

`insertChart(deck, spec, placement)` works on any `PowerPointPresentation`, next to whatever else you draw with
`@reductoai/pptx`. Positions and sizes are in points; a 16:9 slide is 960 by 540.

```js
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { insertChart } from "./consulting-charts.js";

const deck = await PowerPointPresentation.create(); // or PowerPointPresentation.open("deck.pptx")
if (!deck.slides.items.length) deck.slides.add();
deck.slides.items[0].shapes.addTextBox("Price and volume more than offset churn", {
  left: 48, top: 32, width: 864, height: 40,
});

const chart = await insertChart(
  deck,
  {
    kind: "waterfall",
    state: {
      unitPrefix: "$",
      unitSuffix: "m",
      series: [{ name: "Revenue", color: "" }],
      columns: [
        { label: "FY24", kind: "step", values: [120] },
        { label: "Price", kind: "step", values: [14] },
        { label: "Volume", kind: "step", values: [22] },
        { label: "Churn", kind: "step", values: [-9] },
        { label: "FY25", kind: "total" },
      ],
      arrows: [{ from: "FY24", to: "FY25", mode: "percent" }],
    },
  },
  { slide: 0, left: 48, top: 96, width: 864, height: 400, palette: "navy" },
);

await deck.save("bridge.pptx");
const [page] = await deck.toPng({ pages: [chart.slide] });
await (await import("node:fs/promises")).writeFile("bridge.png", page.png);
```

- **Placement:** `slide` is the 0-based slide index, and `left`, `top`, `width` and `height` are the chart's box.
  They override `widthPt` and `heightPt` in the state, so leave those out.
- **Colours:** every series (or group, on a bubble chart) takes a `color`. Give a hex colour, or `""` with `palette` set to take the palette's
  next colour (`navy`, `emerald`, `crimson`, `coral` or `slate`). Don't mix palettes on one deck.
- **Result:** `insertChart` returns the chart's `id`, `slide`, `box` and the full `state` it drew.

## Build a deck from nothing

`ChartDeck` adds the slide furniture a consulting slide has (a tag, an action title, a source line, a brand mark
and a page number) and places charts in named slots: `full`, or `left` and `right` for two side by side.

```js
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { ChartDeck } from "./consulting-charts.js";

// ChartDeck.from takes a deck you opened, such as a client template; its masters and slide size are kept.
const deck = ChartDeck.from(await PowerPointPresentation.create(), { brand: "Acme", palette: "navy" });

const slide = deck.addSlide({
  kicker: "Market",
  title: "Online now carries two thirds of revenue, up from 57% in 2023",
  source: "Source: company filings",
});
await slide.addChart(
  {
    kind: "pie",
    state: {
      holePct: 0,
      slices: [
        { label: "Online", value: 66 },
        { label: "Retail", value: 33 },
      ],
    },
  },
  { slot: "left", chartTitle: "Revenue mix 2025, %" },
);
await slide.addChart(
  {
    kind: "stackedColumn",
    state: {
      series: [
        { name: "Online", color: "" },
        { name: "Retail", color: "" },
      ],
      columns: [
        { label: "2023", values: [40, 30] },
        { label: "2024", values: [52, 31] },
        { label: "2025", values: [66, 33] },
      ],
      cagrArrows: [{ from: "2023", to: "2025" }],
    },
  },
  { slot: "right", chartTitle: "Revenue by channel, $m" },
);

await deck.presentation.save("market.pptx");
```

`addSlide` appends a blank slide and draws the furniture on it, after any slides the deck already has, which it
leaves alone. `addChart` also takes `left`, `top`, `width` and `height` in place of a slot. `slide.slide` is the underlying
`@reductoai/pptx` slide, for anything else you want to draw on it.

## Choose the chart

Pick by the point the slide makes, then read that kind's reference, and only that one. Each has the fields with
their meaning, taken from the source, and a full sample.

<!-- charts -->
| Kind | Chart | Best for | Fields |
| --- | --- | --- | --- |
| `stackedColumn` | Column / Bar / Line / Area / Combination | Time-series evolution, revenue mix, side-by-side comparisons (clustered), ranked players (bar, sorted), price curves (line), mix over time (area: area true, stacked or 100%), revenue with margin (combination) and valuation ranges (football field: bar orientation, line series, errorBars). | [stackedColumn.md](references/stackedColumn.md) |
| `waterfall` | Stacked Waterfall (Bridge) | P&L bridges (Revenue -> Gross Margin -> EBIT), variance analysis, and cash flow walks. | [waterfall.md](references/waterfall.md) |
| `mekko` | Marimekko (Mekko) | 2D market sizing (region width × product mix height) and competitive share maps. | [mekko.md](references/mekko.md) |
| `gantt` | Gantt / Project Timeline | Transformation roadmaps, M&A integration plans, and executive milestone tracking. | [gantt.md](references/gantt.md) |
| `tornado` | Tornado / Butterfly | Valuation/EBITDA sensitivity analysis (tornado) or head-to-head factor comparisons (butterfly). | [tornado.md](references/tornado.md) |
| `bubble` | Bubble 2×2 Strategic Matrix / Scatter | Growth-share portfolios, competitive positioning, initiative prioritization; kind scatter plots two measures without sizes. | [bubble.md](references/bubble.md) |
| `sankey` | Sankey Flow | Income statement flows, customer funnel attribution, and capital/energy allocation. | [sankey.md](references/sankey.md) |
| `table` | Table | Player benchmarks, option scorecards and capability matrices next to the numbers. | [table.md](references/table.md) |
| `table` | Trends table (sample `DEFAULT_TRENDS_TABLE`) | Market trends and what they mean for the business, each rated from negative to positive. | [table.md](references/table.md) |
| `table` | Tick matrix (sample `DEFAULT_TICK_MATRIX`) | Which players cover which steps or capabilities: a tick per covered cell. | [table.md](references/table.md) |
| `logoWall` | Logo wall | The players of a market as a wall of company logos sorted into groups; a placeholder per logo, named after it, for real logos later. | [logoWall.md](references/logoWall.md) |
| `agenda` | Agenda | Table of contents and the chapter divider repeated before each section. | [agenda.md](references/agenda.md) |
| `processFlow` | Process Flow | Project phases, value chains and workplans: a pentagon and chevrons over a table of text boxes. | [processFlow.md](references/processFlow.md) |
| `processFlow` | Value chain (sample `DEFAULT_VALUE_CHAIN`) | A value chain: steps under phase groups, core processes as boxes, support activities spanning all steps. | [processFlow.md](references/processFlow.md) |
| `pie` | Pie / Doughnut | Shares of one total with few slices: mix, split of a sample, revenue by segment. | [pie.md](references/pie.md) |
| `heatmap` | Heatmap | Compare values across a matrix using a shared color scale. | [heatmap.md](references/heatmap.md) |
| `bump` | Bump chart | Track changes in rank over successive periods. | [bump.md](references/bump.md) |
| `smallMultiples` | Small multiples | Compare aligned trends or bars across a grid with a shared value scale. | [smallMultiples.md](references/smallMultiples.md) |
| `boxPlot` | Box and whisker | Compare distributions, medians and outliers from raw observations. | [boxPlot.md](references/boxPlot.md) |
| `funnel` | Funnel | Compare volumes across successive stages. | [funnel.md](references/funnel.md) |
| `treemap` | Treemap | Compare shares of a total by area. | [treemap.md](references/treemap.md) |
| `symbol` | Harvey Ball / Checkbox | A rating or yes / no mark placed next to text, outside a table. | [symbol.md](references/symbol.md) |
<!-- /charts -->

Line, area, bar, clustered, 100% and combination charts are all `stackedColumn` with different options; its
reference lists a sample of each.

[references/actions.md](references/actions.md) maps things you may want to do ("add a CAGR arrow", "break the
axis", "retype one label", "hide the legend") to the field or function that does it. Search it before guessing a
field name.

## Get the spec right

- Give the data lists the reference marks as required. Leave every other field out unless you want to change it:
  the defaults are the standard look.
- Unknown fields, wrong types and names that point at nothing are errors. `insertChart` throws one error listing
  all of them, each naming the field and often the fix (`pie has no field "holPct". Did you mean "holePct"?`).
  Fix them all and run again.
- `validateChartSpec(spec)` checks a spec without drawing it and returns `{ ok, errors, warnings }`. Read the
  warnings too: they flag specs that draw but probably not as meant.
- If you hand the spec to something that wants JSON Schema, `chartSpecJsonSchema()` returns it.

## Look at what you made

Always render the slide and look at it before you report: `deck.toPng({ pages: [index] })`, with 0-based slide
indexes, returns PNG buffers (`.png`), and `deck.toPdf("deck.pdf")` writes the whole deck. Check that:

- every label you expect is there. A missing label means it didn't fit: give the chart a bigger box, drop
  `fontSize` (14 by default), shorten the names or show fewer categories;
- the chart has the room it needs. Two charts side by side each get under half a slide, which suits at most
  six or so categories;
- the title states the takeaway and the numbers on the chart support it.

## Change a chart in an existing deck

```js
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { readCharts, updateChart } from "./consulting-charts.js";

const deck = await PowerPointPresentation.open("market.pptx");
const pie = readCharts(deck).find((c) => c.kind === "pie"); // { id, kind, slide, state }
await updateChart(deck, pie.id, {
  slices: [
    { label: "Online", value: 70 },
    { label: "Retail", value: 30 },
  ],
});
await deck.save("market.pptx");
```

`updateChart` merges the patch over the chart's state and redraws it in place. A patch replaces whole fields, so
pass the complete `slices`, `series` or `columns` list, not one entry.

## What makes the slide read as a consulting slide

- The title is a sentence that states the finding, with its number. The chart is the evidence for that sentence.
- One message per slide. A second message is a second slide.
- Name the unit once, in the chart title or with `unitPrefix` and `unitSuffix`, and say where the data is from.
- Order categories by size unless they have a natural order such as time.
- Use an annotation for the one comparison that matters (a CAGR arrow, a difference arrow, a value line), not for
  every pair.
