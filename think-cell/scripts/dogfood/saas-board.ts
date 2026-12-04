import "../harness/license.ts";
import { DEFAULT_LINE_CHART, ThinkCellDeck } from "../../src/core/index.ts";
import { renderDeck } from "./render.ts";

const deck = await ThinkCellDeck.create({ palette: "navy", brand: "Northwind Analytics" });
const quarters = ["Q1 23", "Q2 23", "Q3 23", "Q4 23", "Q1 24", "Q2 24", "Q3 24", "Q4 24"];

const s1 = deck.addSlide({
  kicker: "Growth",
  title: "ARR reached $48.2m, up 41% year on year, with expansion now a third of new ARR",
  subtitle: "Ending ARR by segment ($m) · New ARR by source ($m)",
  source: "Source: Billing system, Salesforce; finance analysis",
});
await s1.addStackedColumn(
  {
    series: [
      { name: "Enterprise", color: "" },
      { name: "Mid-market", color: "" },
      { name: "SMB", color: "" },
    ],
    columns: quarters.map((label, i) => ({
      label,
      values: [12 + i * 2.1, 9 + i * 1.2, 7.3 + i * 0.35],
    })),
    segmentLabels: "value",
    showTotals: true,
    legendPosition: "series",
    unitPrefix: "",
    unitSuffix: "",
    decimals: 1,
    cagrArrows: [{ from: "Q4 23", to: "Q4 24", caption: "YoY" }],
    diffArrows: [],
  },
  { slot: "left", chartTitle: "Ending ARR by segment ($m)", grouped: true },
);
await s1.addStackedColumn(
  {
    series: [
      { name: "New logo", color: "" },
      { name: "Expansion", color: "" },
      { name: "Churn", color: "" },
    ],
    columns: quarters.map((label, i) => ({
      label,
      values: [2.4 + i * 0.15, 0.8 + i * 0.25, -(0.6 + i * 0.05)],
    })),
    segmentLabels: "value",
    showTotals: true,
    legendPosition: "top",
    legendLayout: "row",
    unitPrefix: "",
    unitSuffix: "",
    decimals: 1,
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "right", chartTitle: "Net new ARR by source ($m)", grouped: true },
);

const s2 = deck.addSlide({
  kicker: "Retention",
  title: "Net revenue retention recovered to 118% as enterprise cohorts expand",
  subtitle: "Net and gross revenue retention, trailing twelve months (%)",
  source: "Source: Billing system cohort analysis",
});
await s2.addStackedColumn(
  {
    ...DEFAULT_LINE_CHART,
    series: [
      { name: "Net revenue retention", color: "", type: "line", marker: "circle", labels: "all" },
      { name: "Gross revenue retention", color: "", type: "line", marker: "square", labels: "all" },
    ],
    columns: quarters.map((label, i) => ({
      label,
      values: [[112, 109, 106, 107, 110, 113, 116, 118][i]!, [91, 90, 88, 89, 90, 91, 92, 92][i]!],
    })),
    unitPrefix: "",
    unitSuffix: "%",
    decimals: 0,
    valueLine: { value: 100, label: "100% = flat cohort" },
  },
  { slot: "full", chartTitle: "Revenue retention, TTM (%)", grouped: true },
);

const s3 = deck.addSlide({
  kicker: "Profitability",
  title: "Operating loss narrows to $3.1m as gross margin expands and S&M scales",
  subtitle: "FY24 P&L bridge ($m)",
  source: "Source: FY24 management accounts",
});
await s3.addWaterfall(
  {
    series: [{ name: "Amount", color: "#94A3B8" }],
    totalColor: "#1E3A5F",
    unitPrefix: "",
    unitSuffix: "",
    columns: [
      { label: "Subscription revenue", kind: "step", values: [41.6] },
      { label: "Services revenue", kind: "step", values: [3.4] },
      { label: "Revenue", kind: "total" },
      { label: "Hosting", kind: "step", values: [-6.2] },
      { label: "Support", kind: "step", values: [-3.1] },
      { label: "Gross profit", kind: "total" },
      { label: "Sales & marketing", kind: "step", values: [-19.8] },
      { label: "R&D", kind: "step", values: [-14.2] },
      { label: "G&A", kind: "step", values: [-4.8] },
      { label: "Operating loss", kind: "total" },
    ],
    arrows: [{ from: "Revenue", to: "Gross profit", mode: "percent" }],
  },
  { slot: "full", grouped: true },
);

const s4 = deck.addSlide({
  kicker: "Efficiency",
  title: "Payback improved in every segment; SMB still takes twice as long as enterprise",
  subtitle: "CAC payback (months) by segment, FY23 vs FY24",
  source: "Source: Finance; Salesforce opportunity data",
});
await s4.addStackedColumn(
  {
    layout: "clustered",
    orientation: "bar",
    series: [
      { name: "FY23", color: "#CBD5E1" },
      { name: "FY24", color: "#1E3A5F" },
    ],
    columns: [
      { label: "Enterprise", values: [16, 13] },
      { label: "Mid-market", values: [21, 17] },
      { label: "SMB", values: [31, 26] },
      { label: "Self-serve", values: [9, 8] },
    ],
    segmentLabels: "value",
    legendPosition: "top",
    legendLayout: "row",
    unitPrefix: "",
    unitSuffix: "",
    decimals: 0,
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "left", chartTitle: "CAC payback (months)", grouped: true },
);
await s4.addPie(
  {
    slices: [
      { label: "Paid search", value: 34 },
      { label: "Outbound", value: 27 },
      { label: "Partners", value: 18 },
      { label: "Events", value: 12 },
      { label: "Organic", value: 9 },
    ],
    holePct: 50,
    labelContent: "both",
    categories: "outside",
    title: "$19.8m",
  },
  { slot: "right", chartTitle: "S&M spend by channel (%)" },
);

const s5 = deck.addSlide({
  kicker: "Plan",
  title: "Three launches in H1 2025 position us for the $60m ARR target",
  subtitle: "2025 product and go-to-market roadmap",
  source: "Source: Product and GTM plans, January 2025",
});
await s5.addGantt(
  {
    rangeStart: "2025-01-01",
    rangeEnd: "2025-12-31",
    today: "2025-02-10",
    accentColor: "#1E3A5F",
    summaryColor: "#0F172A",
    milestoneColor: "#B91C1C",
    showOwner: true,
    rows: [
      {
        workstream: "Product",
        task: "AI insights beta",
        kind: "bar",
        start: "2025-01-06",
        end: "2025-04-30",
        owner: "Product",
        progress: 0.4,
      },
      { workstream: "Product", task: "AI insights GA", kind: "milestone", start: "2025-05-15" },
      {
        workstream: "Product",
        task: "Data connectors v2",
        kind: "bar",
        start: "2025-03-01",
        end: "2025-08-31",
        owner: "Platform",
        progress: 0.1,
      },
      {
        workstream: "Go-to-market",
        task: "EMEA sales hub",
        kind: "bar",
        start: "2025-02-01",
        end: "2025-06-30",
        owner: "Sales",
        progress: 0.2,
      },
      {
        workstream: "Go-to-market",
        task: "Partner programme",
        kind: "bar",
        start: "2025-04-01",
        end: "2025-10-31",
        owner: "Partnerships",
      },
      {
        workstream: "Go-to-market",
        task: "Pricing refresh",
        kind: "milestone",
        start: "2025-07-01",
      },
      { workstream: "Finance", task: "Series C close", kind: "milestone", start: "2025-03-31" },
      {
        workstream: "Finance",
        task: "SOC 2 Type II audit",
        kind: "bar",
        start: "2025-06-01",
        end: "2025-09-30",
        owner: "Security",
      },
    ],
  } as never,
  { slot: "full" },
);

await renderDeck("saas-board", await deck.toBytes());
