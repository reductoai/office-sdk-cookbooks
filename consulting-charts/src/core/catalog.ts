import type { SpecKind } from "./spec.ts";

export type ChartCatalogEntry = {
  kind: SpecKind;
  componentType: string;
  name: string;
  /** Whether the output embeds a native OOXML `c:chart` part or pure PowerPoint vector shapes. */
  rendering: "native-chart+shapes" | "native-shapes";
  bestFor: string;
  keyAnnotations: string[];
  /** A slide pattern of the kind: the exported sample state it starts from (`DEFAULT_TRENDS_TABLE`). */
  sample?: string;
};

/** Machine-readable catalog of supported corporate chart generators for agent discovery. */
export const CHART_CATALOG: readonly ChartCatalogEntry[] = [
  {
    kind: "stackedColumn",
    componentType: "reducto.stackedColumn",
    name: "Column / Bar / Line / Area / Combination",
    rendering: "native-chart+shapes",
    bestFor:
      "Time-series evolution, revenue mix, side-by-side comparisons (clustered), ranked players (bar, sorted), price curves (line), mix over time (area: area true, stacked or 100%), revenue with margin (combination) and valuation ranges (football field: bar orientation, line series, errorBars).",
    keyAnnotations: [
      "series[].type: column | line | net | table; axis: primary | secondary; marker; smooth; lineStyle; labels",
      "errorBars: [{ from, to, weight }] between two series",
      "orientation: column | bar",
      "dateAxis projects ISO dates by elapsed time on lines. averageLines recompute on edits and accept series and weightBy.",
      "area: true draws the stacked or 100% layout as areas",
      "layout: stacked | 100% | clustered",
      "categoryOrder: sheet | reverse | descending | ascending",
      "segmentOrder: sheet | reverse",
      "Series labels in place of a legend",
      "CAGR arrows",
      "Delta/level difference arrows",
      "Segment % / value labels",
      "Totals",
      "Connectors",
      "Value line",
      "Managed legend",
    ],
  },
  {
    kind: "waterfall",
    componentType: "reducto.waterfall",
    name: "Stacked Waterfall (Bridge)",
    rendering: "native-shapes",
    bestFor:
      "P&L bridges (Revenue -> Gross Margin -> EBIT), variance analysis, and cash flow walks.",
    keyAnnotations: [
      "Horizontal bars with optional reverseRows, or vertical columns",
      "Subtotals & Totals",
      "Stacked step series",
      "Connectors",
      "Difference arrows (% or Δ)",
    ],
  },
  {
    kind: "mekko",
    componentType: "reducto.mekko",
    name: "Marimekko (Mekko)",
    rendering: "native-shapes",
    bestFor: "2D market sizing (region width × product mix height) and competitive share maps.",
    keyAnnotations: [
      "Proportional column widths",
      "Ridge outline, gridlines and unit-axis maximum, mean or weighted mean",
      "Segment % & absolute labels",
      "Share span bracket",
    ],
  },
  {
    kind: "gantt",
    componentType: "reducto.gantt",
    name: "Gantt / Project Timeline",
    rendering: "native-shapes",
    bestFor: "Transformation roadmaps, M&A integration plans, and executive milestone tracking.",
    keyAnnotations: [
      "Quarter/Month header",
      "Workstream bands",
      "Phase bars with % progress",
      "Milestones",
      "Today line",
      "Owner column",
      "Harvey Balls",
    ],
  },
  {
    kind: "tornado",
    componentType: "reducto.tornado",
    name: "Tornado / Butterfly",
    rendering: "native-shapes",
    bestFor:
      "Valuation/EBITDA sensitivity analysis (tornado) or head-to-head factor comparisons (butterfly).",
    keyAnnotations: [
      "Zero/base spine",
      "Auto-sort by swing",
      "Total swing column",
      "Direct labels",
    ],
  },
  {
    kind: "bubble",
    componentType: "reducto.bubble",
    name: "Bubble 2×2 Strategic Matrix / Scatter",
    rendering: "native-shapes",
    bestFor:
      "Growth-share portfolios, competitive positioning, initiative prioritization; kind scatter plots two measures without sizes.",
    keyAnnotations: [
      "2×2 quadrant dividers",
      "Corner quadrant labels",
      "Area-proportional bubbles",
      "Group legend",
      "Scatter markers, a shape per group",
    ],
  },
  {
    kind: "sankey",
    componentType: "reducto.sankey",
    name: "Sankey Flow",
    rendering: "native-shapes",
    bestFor: "Income statement flows, customer funnel attribution, and capital/energy allocation.",
    keyAnnotations: ["Native Bézier flow ribbons", "Multi-stage node totals", "Auto-colored links"],
  },
  {
    kind: "table",
    componentType: "reducto.table",
    name: "Table",
    rendering: "native-shapes",
    bestFor: "Player benchmarks, option scorecards and capability matrices next to the numbers.",
    keyAnnotations: [
      "Auto-sized columns",
      "Harvey balls",
      "Checkboxes",
      "Inline bars",
      "Ruled header",
    ],
  },
  {
    kind: "table",
    componentType: "reducto.table",
    name: "Trends table",
    rendering: "native-shapes",
    bestFor: "Market trends and what they mean for the business, each rated from negative to positive.",
    keyAnnotations: [
      "Block row headers (rowHeader: block)",
      "Bulleted cells with **bold** words",
      "Rating arrows with a legend",
      "Bar column headers, dashed rules",
      "Column width weights",
    ],
    sample: "DEFAULT_TRENDS_TABLE",
  },
  {
    kind: "table",
    componentType: "reducto.table",
    name: "Tick matrix",
    rendering: "native-shapes",
    bestFor: "Which players cover which steps or capabilities: a tick per covered cell.",
    keyAnnotations: [
      "Chevron column headers (header: chevron)",
      "Group bars over runs of columns",
      "Ticks (tick cells)",
      "Tinted row headers (rowHeader: tint)",
    ],
    sample: "DEFAULT_TICK_MATRIX",
  },
  {
    kind: "logoWall",
    componentType: "reducto.logo-wall",
    name: "Logo wall",
    rendering: "native-shapes",
    bestFor: "The players of a market as a wall of company logos sorted into groups; a placeholder per logo, named after it, for real logos later.",
    keyAnnotations: [
      "Groups side by side under header bars (layout: columns) or stacked beside label blocks (layout: rows)",
      "One placeholder size and one name size for the whole wall",
      "perRow: logos per row in every group (automatic by default)",
      "highlight: names drawn with an accent border and bold text",
    ],
  },
  {
    kind: "agenda",
    componentType: "reducto.agenda",
    name: "Agenda",
    rendering: "native-shapes",
    bestFor: "Table of contents and the chapter divider repeated before each section.",
    keyAnnotations: [
      "Current chapter and its parents highlighted",
      "Collapsed subchapters",
      "One chapter list shared by every copy",
    ],
  },
  {
    kind: "processFlow",
    componentType: "reducto.processFlow",
    name: "Process Flow",
    rendering: "native-shapes",
    bestFor:
      "Project phases, value chains and workplans: a pentagon and chevrons over a table of text boxes.",
    keyAnnotations: [
      "Numbered steps",
      "Group bars spanning steps (phases, workstreams)",
      "Row titles (what / how / who)",
      "Current step highlighted, others muted",
      "Row or column striping",
      "Text boxes that span steps, with their own fill",
    ],
  },
  {
    kind: "processFlow",
    componentType: "reducto.processFlow",
    name: "Value chain",
    rendering: "native-shapes",
    bestFor: "A value chain: steps under phase groups, core processes as boxes, support activities spanning all steps.",
    keyAnnotations: [
      "Row groups: labels on end with a bracket",
      "Accent-filled boxes and a legend saying what they mean",
      "Empty cells draw no box",
      "Rows that span every step",
    ],
    sample: "DEFAULT_VALUE_CHAIN",
  },
  {
    kind: "pie",
    componentType: "reducto.pie",
    name: "Pie / Doughnut",
    rendering: "native-chart+shapes",
    bestFor: "Shares of one total with few slices: mix, split of a sample, revenue by segment.",
    keyAnnotations: [
      "Doughnut hole size (0 draws a pie)",
      "One slice pulled out",
      "Slice order: sheet order either way, ascending or descending",
      "Rotation",
      "Labels: percent, value or both; inside when they fit",
      "Category labels outside with leader lines, or a legend",
      "Title in the doughnut hole",
    ],
  },
  { kind: "heatmap", componentType: "reducto.heatmap", name: "Heatmap", rendering: "native-shapes",
    bestFor: "Compare values across a matrix using a shared color scale.", keyAnnotations: ["Rows of values by column, optional [min, max] domain"] },
  { kind: "bump", componentType: "reducto.bump", name: "Bump chart", rendering: "native-shapes",
    bestFor: "Track changes in rank over successive periods.", keyAnnotations: ["Highest value first unless ascending is true"] },
  { kind: "smallMultiples", componentType: "reducto.smallMultiples", name: "Small multiples", rendering: "native-shapes",
    bestFor: "Compare aligned trends or bars across a grid with a shared value scale.", keyAnnotations: ["Set across and mark (line or bar)"] },
  { kind: "boxPlot", componentType: "reducto.boxPlot", name: "Box and whisker", rendering: "native-shapes",
    bestFor: "Compare distributions, medians and outliers from raw observations.", keyAnnotations: ["Inclusive quartiles, whiskers and individual outliers"] },
  { kind: "funnel", componentType: "reducto.funnel", name: "Funnel", rendering: "native-shapes",
    bestFor: "Compare volumes across successive stages.", keyAnnotations: ["Stages in input order, widths proportional to values"] },
  { kind: "treemap", componentType: "reducto.treemap", name: "Treemap", rendering: "native-shapes",
    bestFor: "Compare shares of a total by area.", keyAnnotations: ["Binary area partition with optional per-item colors"] },
  {
    kind: "symbol",
    componentType: "reducto.symbol",
    name: "Harvey Ball / Checkbox",
    rendering: "native-shapes",
    bestFor: "A rating or yes / no mark placed next to text, outside a table.",
    keyAnnotations: [
      "Harvey ball fill in quarters (0 to 1)",
      "Checkbox: tick, cross or empty",
      "Font Size sets the diameter; the frame never scales it",
    ],
  },
];
