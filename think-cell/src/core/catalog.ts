import type { ThinkCellChartKind } from "./spec.ts";

export type ChartCatalogEntry = {
  kind: ThinkCellChartKind;
  componentType: string;
  name: string;
  /** Whether the output embeds a native OOXML `c:chart` part or pure PowerPoint vector shapes. */
  rendering: "native-chart+shapes" | "native-shapes";
  bestFor: string;
  keyAnnotations: string[];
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
      "series[].type: column | line; axis: primary | secondary; marker; smooth; lineStyle; labels",
      "errorBars: [{ from, to, weight }] between two series",
      "orientation: column | bar",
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
