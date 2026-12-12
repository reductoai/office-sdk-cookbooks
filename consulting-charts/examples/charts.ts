import { theme } from "./theme.ts";
import {
  type ChartSpec,
  averageLine,
  netLine,
  tableRow,
  dumbbell,
  slopegraph,
  bump,
  heatmap,
  smallMultiples,
  boxPlot,
  pareto,
  funnel,
  treemap,
  area,
  annotate,
  bars,
  callout,
  differenceArrow,
  interval,
  line,
  plot,
  points,
  referenceLine,
} from "@reductoai/charts";

const financials = [
  { year: 2023, services: 30, product: 62, margin: 20 },
  { year: 2024, services: 39, product: 69, margin: 23 },
  { year: 2025, services: 44, product: 86, margin: 15 },
  { year: 2026, services: 52, product: 94, margin: 18 },
];

const revenue = plot({
  data: financials,
  x: "year",
  unitPrefix: "$",
  unitSuffix: "m",
  segmentLabels: "value",
  secondaryUnit: { suffix: "%" },
  legendPosition: "bottom",
  layers: [
    bars("services", { name: "Services", color: theme.mint }),
    bars("product", { name: "Product", color: theme.forest }),
    line("margin", { name: "Margin", axis: "secondary", marker: "circle", color: theme.accent }),
  ],
});

const valuation = plot({
  data: [
    { method: "Trading peers", low: 29, high: 47, estimate: 41 },
    { method: "Transactions", low: 39, high: 62, estimate: 45 },
    { method: "Discounted cash flow", low: 29, high: 54, estimate: 48 },
  ],
  x: "method",
  orientation: "bar",
  unitPrefix: "$",
  axisMin: 20,
  layers: [
    interval("low", "high", { weight: 18, color: theme.mint }),
    points("estimate", { color: theme.forest }),
    referenceLine(34, { label: "Current", color: theme.green }),
  ],
});

const bridge = annotate(
  {
    kind: "waterfall",
    state: {
      series: [{ name: "Change", color: theme.mint }],
      totalColor: theme.forest,
      unitPrefix: "$",
      unitSuffix: "m",
      columns: [
        { label: "2025", kind: "step", values: [130] },
        { label: "Volume", kind: "step", values: [23] },
        { label: "Pricing", kind: "step", values: [8] },
        { label: "Churn", kind: "step", values: [-15] },
        { label: "2026", kind: "total" },
      ],
    },
  },
  referenceLine(100, { label: "Plan", color: theme.green }),
  differenceArrow("2025", "2026"),
);

const mix = plot({
  data: financials,
  x: "year",
  unitPrefix: "$",
  unitSuffix: "m",
  showTotals: true,
  layers: [
    area("services", { name: "Services", color: theme.mint }),
    area("product", { name: "Product", color: theme.forest }),
  ],
});

const share: ChartSpec = {
  kind: "pie",
  state: {
    title: "$146m",
    holePct: 60,
    rotation: 25,
    pulled: "Services",
    slices: [
      { label: "Product", value: 94, color: theme.forest },
      { label: "Services", value: 52, color: theme.mint },
    ],
  },
};

const markets: ChartSpec = {
  kind: "bubble",
  state: {
    xAxisTitle: "Growth",
    yAxisTitle: "Margin",
    xSuffix: "%",
    ySuffix: "%",
    sizeTitle: "Revenue ($m)",
    groups: [
      { name: "Mature", color: theme.forest },
      { name: "Emerging", color: theme.mint },
    ],
    points: [
      { label: "North", group: "Mature", x: 4, y: 21, size: 54 },
      { label: "West", group: "Mature", x: 7, y: 17, size: 40 },
      { label: "East", group: "Emerging", x: 16, y: 15, size: 32 },
      { label: "South", group: "Emerging", x: 20, y: 11, size: 20 },
    ],
  },
};

const plan = [
  { x: 2023, y: 88 },
  { x: 2024, y: 105 },
  { x: 2025, y: 125 },
  { x: 2026, y: 151 },
];
const outlook = plot({
  unitPrefix: "$",
  unitSuffix: "m",
  legendPosition: "bottom",
  layers: [
    bars(financials, { x: "year", y: "product", name: "Product", color: theme.forest }),
    line(plan, { name: "Plan", marker: "circle", color: theme.accent }),
    referenceLine(110, { label: "Target", color: theme.green }),
    referenceLine(180, { label: "Stretch", color: theme.forest, extend: true }),
    callout(2025, "Plan", "Revised plan", theme.forest),
  ],
});

export { revenue, valuation, bridge, mix, share, markets, outlook };

const changes = [
  { label: "North", before: 48, after: 64, color: theme.forest },
  { label: "East", before: 56, after: 43, color: theme.green },
  { label: "West", before: 31, after: 50, color: theme.accent },
  { label: "South", before: 39, after: 32, color: theme.muted },
];
const matrix = {
  columns: ["Q1", "Q2", "Q3", "Q4"],
  rows: [
    { label: "North", values: [48, 45, 57, 64] },
    { label: "East", values: [56, 52, 48, 43] },
    { label: "West", values: [31, 38, 44, 50] },
    { label: "South", values: [39, 42, 36, 32] },
  ],
  unitSuffix: "%",
};
const colors = [theme.forest, theme.green, theme.accent, theme.muted];
const costs = [
  { label: "Labor", value: 42 },
  { label: "Rent", value: 18 },
  { label: "Freight", value: 24 },
  { label: "IT", value: 10 },
  { label: "Other", value: 6 },
];
export const comparison = dumbbell({
  data: changes,
  names: ["Q1", "Q4"],
  colors: [theme.accent, theme.forest],
  unitSuffix: "%",
});
export const slopes = slopegraph({ data: changes, names: ["Q1", "Q4"], unitSuffix: "%" });
export const ranks = bump({ ...matrix, colors });
export const scores = heatmap({ ...matrix, colors: ["#E2F6EB", theme.mint, theme.accent, theme.green, theme.forest] });
export const trends = smallMultiples({ ...matrix, across: 2, colors: [theme.forest] });
export const distribution = boxPlot({
  unitSuffix: " days",
  colors: [theme.green],
  rows: [
    { label: "North", values: [2, 4, 4, 5, 6, 8, 9, 10, 21] },
    { label: "East", values: [5, 7, 8, 10, 11, 12, 13, 15, 17] },
    { label: "West", values: [3, 4, 5, 5, 6, 7, 8, 9, 10] },
    { label: "South", values: [6, 7, 8, 9, 10, 11, 14, 15, 18] },
  ],
});
export const drivers = pareto({ data: costs, colors: [theme.forest, theme.accent], unitPrefix: "$", unitSuffix: "m" });
export const pipeline = funnel({
  colors: [theme.mint, theme.accent, theme.green, theme.forest],
  items: [
    { label: "Leads", value: 1200 },
    { label: "Qualified", value: 800 },
    { label: "Proposals", value: 480 },
    { label: "Wins", value: 240 },
  ],
});
export const spend = treemap({
  items: costs,
  colors: [theme.forest, theme.mint, theme.green, theme.accent, theme.muted],
  unitPrefix: "$",
  unitSuffix: "m",
});
export const dates = plot({
  dateAxis: true,
  layers: [
    line(
      [
        { x: "2026-01-01", y: 12 },
        { x: "2026-02-01", y: 20 },
        { x: "2026-05-01", y: 19 },
        { x: "2026-08-01", y: 32 },
      ],
      { name: "Orders", color: theme.forest, marker: "circle", labels: "all" },
    ),
    averageLine({ series: "Orders", color: theme.green }),
  ],
});
export const targets = plot({
  data: [
    { q: "Q1", actual: 42, plan: 50, units: 10 },
    { q: "Q2", actual: 55, plan: 52, units: 14 },
    { q: "Q3", actual: 60, plan: 56, units: 16 },
    { q: "Q4", actual: 72, plan: 65, units: 20 },
  ],
  x: "q",
  unitSuffix: "%",
  legendPosition: "bottom",
  layers: [
    bars("actual", { name: "Utilization", color: theme.forest }),
    netLine("plan", { name: "Plan", netJoin: "step", color: theme.accent }),
    tableRow("units", { name: "Sites", unit: { suffix: "" } }),
    averageLine({ series: "Utilization", weightBy: "Sites", label: "Weighted mean", color: theme.green }),
  ],
});
export const horizontal: ChartSpec = { ...bridge, state: { ...bridge.state, orientation: "bar" } };
export const economics: ChartSpec = {
  kind: "mekko",
  state: {
    axis: "unit",
    axisMax: 100,
    percentAxis: true,
    gridlines: true,
    ridge: true,
    average: "weighted",
    unitPrefix: "$",
    series: [
      { name: "Labor", color: theme.forest },
      { name: "Materials", color: theme.mint },
    ],
    columns: [
      { label: "North", values: [23, 22], width: 4 },
      { label: "East", values: [34, 35], width: 3 },
      { label: "West", values: [18, 16], width: 2 },
      { label: "South", values: [42, 36], width: 5 },
    ],
  },
};
