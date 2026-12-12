# @reductoai/charts

An ESM chart library for typed row data, JSON chart specs, SVG previews and editable PowerPoint output. This alpha is built locally. The default entry depends only on Zod. It runs without a browser or Office SDK.

## Compose a PowerPoint slide with Office.js

Install the optional `@reductoai/pptx` peer and configure `REDUCTO_API_KEY`. In Node, create or open the presentation through the SDK. Use the slide’s shapes collection for native content and pass the same presentation to `insertChart`. Positions and sizes are in points. Slide indices start at zero.

```ts
import { writeFile } from "node:fs/promises";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { plot, bars, line } from "@reductoai/charts";
import { insertChart } from "@reductoai/charts/pptx";

const deck = await PowerPointPresentation.create();
const slide = deck.slides.add();
const title = slide.shapes.addTextBox("Revenue exceeded plan in 2026", {
  left: 48, top: 32, width: 650, height: 44,
});
Object.assign(title.textFrame.textRange.font, { size: 26, bold: true, color: "#004B36" });

const spec = plot({
  data: [{ year: 2025, revenue: 130, plan: 135 }, { year: 2026, revenue: 146, plan: 140 }],
  x: "year",
  unitPrefix: "$",
  unitSuffix: "m",
  layers: [bars("revenue"), line("plan", { marker: "circle" })],
});
const { box } = await insertChart(deck, spec, {
  slide: 0, grouped: true, left: 48, top: 100, width: 540, height: 300,
});
slide.shapes.addTextBox("$6m above plan", {
  left: box.left + box.width + 24, top: box.top, width: 220, height: 40,
});
await writeFile("revenue.pptx", await deck.toBytes());
```

The packaged `officejs.ts` example imports 20 specs from `charts.ts`. Edit `theme.ts` to change the shared greens, Georgia headlines and Arial body text. Chart labels inherit the PowerPoint theme font. It places two charts on one slide, positions native commentary beside each remaining chart, then reopens the file to check the chart count. Use `grouped: true` for studio datasheet editing. Omit it on column-family charts to expose the native PowerPoint chart and linked annotations separately.

## Render an SVG

```ts
import { plot, bars, line, compile, renderSvg } from "@reductoai/charts";

const spec = plot({
  data: [
    { year: 2025, revenue: 130, margin: 20 },
    { year: 2026, revenue: 146, margin: 24 },
  ],
  x: "year",
  unitPrefix: "$",
  unitSuffix: "m",
  secondaryUnit: { suffix: "%" },
  layers: [
    bars("revenue"),
    line("margin", { axis: "secondary", marker: "circle" }),
  ],
});

const scene = compile(spec, { width: 600, height: 320, locale: "en-US" });
const svg = renderSvg(scene);
```

## Choose a chart

These helpers all return JSON chart specs. Pass them to `compile` for SVG or to `insertChart` for PowerPoint. The first three combine existing series and keep the column-family datasheet. The other six use grouped PowerPoint shapes. Edit their state through `readCharts` and `updateChart`. They have no dedicated studio datasheet.

| Helper | Input | Meaning |
| --- | --- | --- |
| `dumbbell` | `{ data: [{label, before, after}] }` | Two points joined per category. Set names and colors as pairs. |
| `slopegraph` | `{ data: [{label, before, after}] }` | Change across two periods. Each row becomes a line. |
| `pareto` | `{ data: [{label, value}] }` | Descending bars with cumulative share on a 0–100% axis. Rebuild from the source after changes to recalculate the ordering and shares. |
| `bump` | `{ columns, rows: [{label, values}] }` | Rank raw observations within each period. Highest first by default. Set ascending for lower-is-better metrics. Ties retain input order. |
| `heatmap` | Same matrix | Equal-width color bins from low to high. Set a shared domain and colors for comparisons across slides. |
| `smallMultiples` | Same matrix | One panel per row on a common zero-inclusive scale. Set across for the column count and mark to "line" or "bar". |
| `boxPlot` | `{ rows: [{label, values}] }` | Raw observations. Inclusive quartiles, median, whiskers to the last observations within 1.5 IQR and separate outliers. Use boxStats(values) for the numbers. |
| `funnel` | `{ items: [{label, value}] }` | Centered stages in input order with proportional widths. |
| `treemap` | Same items | Flat area partition. Zero values occupy no space. |

```ts
import { bump, heatmap, smallMultiples } from "@reductoai/charts";
const adoption = {
  columns: ["Q1", "Q2", "Q3"],
  rows: [
    { label: "East", values: [56, 52, 48] },
    { label: "West", values: [31, 38, 50] },
  ],
  unitSuffix: "%",
};
const rankings = bump(adoption);
const matrix = heatmap({ ...adoption, domain: [0, 100] });
const panels = smallMultiples({ ...adoption, across: 2 });
```

## Compose additional layers

```ts
import { plot, bars, netLine, tableRow, averageLine } from "@reductoai/charts";

const utilization = plot({
  data: [
    { quarter: "Q1", actual: 42, plan: 50, sites: 10 },
    { quarter: "Q2", actual: 55, plan: 52, sites: 14 },
  ],
  x: "quarter", unitSuffix: "%",
  layers: [
    bars("actual"),
    netLine("plan", { netJoin: "step" }),
    tableRow("sites", { unit: { suffix: "" } }),
    averageLine({ series: "actual", weightBy: "sites" }),
  ],
});
```

- Average lines recompute from the chart state on each draw. Reference a series by its display name or omit series to average column totals. Null observations and zero weights are skipped. Weights must be nonnegative.
- For a dumbbell, combine `interval("before", "after", { caps: false })` with `points("before")` and `points("after")` on a horizontal plot. The interval reuses both endpoints even when declared first.
- Use `dateAxis: true` on a vertical line plot with two or more strictly increasing YYYY-MM-DD labels. Horizontal distance follows elapsed days. The category labels stay in ISO format.
- Waterfalls accept `orientation: "bar"` and `reverseRows: true` for bottom-to-top order. Horizontal layouts support reference lines and difference arrows. CAGR arrows, breaks, series labels and manual label overrides require vertical columns.
- A Mekko accepts `ridge: true` and `gridlines: true`. For `axis: "unit"`, use `axisMax` to extend the scale and `average: "weighted"` to weight column totals by displayed width. Use "mean" to weight each column equally.

## Working with specs

- Each row is one category. Each numeric field becomes a series when referenced by a layer. Use null for missing values. Give categories and series unique names for reliable annotation lookup.
- Use bars, area, line, points and interval for categorical plots. Intervals take two distinct field names, with optional weight and color. Stacking is the default. Set layout to "clustered" or "100%" for other bar arrangements. Areas support vertical stacked and percentage plots. Points use a categorical axis. Use the bubble spec for continuous XY data.
- Use referenceLine, differenceArrow and cagrArrow in layers or pass them to annotate(spec, ...annotations) on a column-family or waterfall spec. Categorical plots accept multiple reference lines. Use axis: "secondary" for a secondary scale or extend: true to include a target in the automatic range. Waterfalls accept one reference line. Difference arrows require bars or a waterfall. Native rules still apply, including suppression of CAGR on percentage areas.
- With built-in layers, the output of plot is a serialisable ChartSpec. Column-family specs retain the existing stackedColumn discriminator for compatibility. You can also pass any of the 19 spec kinds directly to compile. Use chartSpecJsonSchema() for the accepted fields and validateChartSpec(spec) for semantic errors and warnings.
- Dimensions and font sizes are in points. Formatting in the spec takes precedence over compile locale and grouping options. Inspect scene.dropped for labels the layout could not place.

## Combining data sources

Pass rows directly to a series when it has its own data. The default fields are x and y. Shared rows set the initial category order, then new categories appear in first-seen order. Categories join by their displayed string, so 2025 and "2025" match. Each source needs unique categories. Missing values become null.

```ts
import { bars, line, referenceLine, callout, plot, compile, layer } from "@reductoai/charts";

const actual = bars([{ year: 2024, sales: 95 }, { year: 2025, sales: 115 }],
  { x: "year", y: "sales", name: "Actual" });
const plan = line([{ x: 2025, y: 120 }, { x: 2026, y: 135 }], { name: "Plan" });
const chart = plot({
  layers: [
    actual, plan,
    referenceLine(100, { label: "Floor" }),
    referenceLine(160, { label: "Stretch", extend: true }),
    callout(2026, "Plan", "Forecast"),
  ],
});
```

Callouts track a named series and category through edits. If the point disappears, the scene reports the missing anchor in `dropped`.

## Writing a layer

Use a layer to contribute values before scales are calculated. Its layout runs with the final coordinates. This example adds a goal marker that another layer can label.

```ts
const goal = layer({
  domains: { primary: [150] },
  layout({ point }) {
    const at = point("2025", 150);
    return {
      marks: [{ kind: "disc", role: "goal", disc: { ...at, r: 4 }, fill: "#004B36" }],
      anchors: [{ series: "Goal", category: "2025", at }],
    };
  },
});
const scene = compile(plot({ layers: [actual, goal, callout(2025, "Goal", "Goal")] }));
```

Include a built-in series to establish categories. Data layers run before annotations. Set phase to "annotation" to read anchors from all data layers. Use guides to reserve space and return labels to participate in collision handling. Custom layers contain functions, so plot returns a local Composition. Compile it for SVG or use emitScene for PowerPoint. Only built-in layers round-trip as editable chart state.

## Custom overlays

Overlays participate in guide measurement and label placement for column, bar, line, area and waterfall layouts. They use the chart's existing domains. Set explicit axis limits in the spec if more range is needed.

```ts
const marked = compile(spec, {
  overlays: [{
    layout({ anchor }) {
      const at = anchor("2026", "margin");
      if (!at) return {};
      return { marks: [{
        kind: "disc", role: "highlight", disc: { ...at, r: 6 },
        fill: "", stroke: { color: "#00854A", weight: 2 },
      }] };
    },
  }],
});
```

An overlay can supply guides with side and size(plot). Its layout receives frame, plot, fontSize and slots in guide order. Return marks and optional LabelSpec objects with unique IDs. The kernel entry exports geometry, scales, guides, text measurement and label candidate helpers. For waterfall use anchor(category) to locate the closing level. For bars use anchor(category, series) for a segment endpoint or omit the series for the high edge. Lines and areas require a series name. A missing endpoint returns undefined.

## Rendering

- The SVG entry exports renderSvg(scene) for use without importing the compiler. SVG uses the scene's measured lines and requests Aptos with system fallbacks. Font substitution, Office presets, hatches and smoothed lines can differ from the PowerPoint rendering. No fonts are bundled.
- For PowerPoint, install the optional @reductoai/pptx peer and import insertChart from @reductoai/charts/pptx. Call await insertChart(deck, spec, { slide: 0, grouped: true, width: 600, height: 320 }) for a chart that can be edited from its saved state.
- Custom overlay functions belong to compilation and are excluded from saved specs. Use emitScene(scene, slide) from the PowerPoint entry to draw an already compiled scene with its overlays. This lower-level call omits the managed chart tags used for later updates.
