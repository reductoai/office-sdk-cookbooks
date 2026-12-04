import "../harness/license.ts";
import { ThinkCellDeck } from "../../src/core/index.ts";
import { renderDeck } from "./render.ts";

const deck = await ThinkCellDeck.create({ palette: "navy", brand: "Northwind Manufacturing" });
const chapters = [
  { title: "Executive summary", level: 0 },
  { title: "Network performance", level: 0 },
  { title: "Throughput and OEE", level: 1 },
  { title: "Cost to serve", level: 1 },
  { title: "Transformation roadmap", level: 0 },
  { title: "Appendix: plant-level detail", level: 0, split: true },
];

const s1 = deck.addSlide({ kicker: "Agenda", title: "Operations review, Q3 FY25", source: "" });
await s1.addAgenda({ chapters, current: "Network performance", style: "boxed" }, { slot: "full" });

const s2 = deck.addSlide({
  kicker: "Network performance",
  title: "OEE recovered to 71% in Q3 as unplanned downtime fell by a third since Q1",
  subtitle: "Overall equipment effectiveness by plant (%) · Downtime hours by cause",
  source: "Source: MES data, plant reports Jul-Sep 2025",
});
await s2.addStackedColumn(
  {
    series: [
      { name: "Monterrey", color: "", type: "line", marker: "circle", labels: "last" },
      { name: "Columbus", color: "", type: "line", marker: "square", labels: "last" },
      { name: "Wroclaw", color: "", type: "line", marker: "triangle", labels: "last" },
      { name: "Network target", color: "#9CA3AF", type: "line" },
    ],
    columns: ["Q3 FY24", "Q4 FY24", "Q1 FY25", "Q2 FY25", "Q3 FY25"].map((label, i) => ({
      label,
      values: [[64, 66, 61, 68, 73][i], [70, 69, 66, 69, 72][i], [58, 60, 57, 63, 67][i], 75],
    })),
    layout: "stacked",
    segmentLabels: "value",
    legendPosition: "series",
    decimals: 0,
    unitSuffix: "%",
    axisMin: 50,
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "left", chartTitle: "OEE by plant (%)", grouped: true },
);
await s2.addStackedColumn(
  {
    series: [
      { name: "Mechanical failure", color: "" },
      { name: "Changeover overrun", color: "" },
      { name: "Material shortage", color: "" },
      { name: "Quality hold", color: "" },
    ],
    columns: ["Q1 FY25", "Q2 FY25", "Q3 FY25"].map((label, i) => ({
      label,
      values: [[410, 330, 240][i], [260, 220, 190][i], [180, 210, 95][i], [60, 45, 52][i]],
    })),
    layout: "stacked",
    segmentLabels: "value",
    showTotals: true,
    legendPosition: "series",
    decimals: 0,
    cagrArrows: [],
    diffArrows: [{ from: "Q1 FY25", to: "Q3 FY25", mode: "percent" }],
  },
  { slot: "right", chartTitle: "Unplanned downtime (hours)", grouped: true },
);

const s3 = deck.addSlide({
  kicker: "Cost to serve",
  title: "Freight and expediting explain 80% of the $14m cost-to-serve overrun",
  subtitle: "Cost to serve, budget vs actual YTD ($m)",
  source: "Source: Finance GL, logistics TMS extracts",
});
await s3.addWaterfall(
  {
    series: [{ name: "Cost", color: "" }],
    columns: [
      { label: "Budget YTD", kind: "step", values: [212] },
      { label: "Inbound freight", kind: "step", values: [6.4] },
      { label: "Expedited shipments", kind: "step", values: [4.8] },
      { label: "Warehouse labour", kind: "step", values: [2.9] },
      { label: "Packaging", kind: "step", values: [1.1] },
      { label: "Energy hedge gain", kind: "step", values: [-1.6] },
      { label: "Actual YTD", kind: "total" },
    ],
    decimals: 1,
    arrows: [],
  },
  { slot: "full", grouped: true },
);

const s4 = deck.addSlide({
  kicker: "Cost to serve",
  title: "Inventory moves through three DCs; Columbus carries 46% of finished-goods volume",
  subtitle: "Finished-goods flow by plant, DC and channel (kt, YTD)",
  source: "Source: WMS shipment data",
});
await s4.addSankey(
  {
    unitSuffix: " kt",
    links: [
      { source: "Monterrey", target: "Laredo DC", value: 42 },
      { source: "Monterrey", target: "Columbus DC", value: 18 },
      { source: "Columbus", target: "Columbus DC", value: 55 },
      { source: "Wroclaw", target: "Rotterdam DC", value: 38 },
      { source: "Wroclaw", target: "Columbus DC", value: 4 },
      { source: "Laredo DC", target: "Retail", value: 26 },
      { source: "Laredo DC", target: "Distributors", value: 16 },
      { source: "Columbus DC", target: "Retail", value: 41 },
      { source: "Columbus DC", target: "E-commerce", value: 22 },
      { source: "Columbus DC", target: "Distributors", value: 14 },
      { source: "Rotterdam DC", target: "Retail", value: 20 },
      { source: "Rotterdam DC", target: "Distributors", value: 18 },
    ],
  },
  { slot: "full", grouped: true },
);

const s5 = deck.addSlide({
  kicker: "Transformation roadmap",
  title: "The lean programme rolls out in four waves; Wroclaw goes first to prove the model",
  subtitle: "Programme phases and key activities",
  source: "Source: Transformation office",
});
await s5.addProcessFlow(
  {
    steps: [
      { label: "Diagnose" },
      { label: "Design" },
      { label: "Pilot" },
      { label: "Scale" },
      { label: "Sustain" },
    ],
    groups: [
      { label: "Wave 1: Wroclaw", from: "Diagnose", to: "Pilot" },
      { label: "Waves 2-4: Columbus, Monterrey, suppliers", from: "Scale", to: "Sustain" },
    ],
    rows: [
      {
        title: "Activities",
        cells: [
          "Value-stream mapping of top 20 SKUs; loss tree",
          "Target operating model, standard work, KPI tree",
          "8-week pilot on Line 3 with daily performance dialogues",
          "Roll out to 14 lines with internal coaches",
          "Lean academy, quarterly maturity audits",
        ],
      },
      {
        title: "Owner",
        cells: ["Plant GM", "Ops excellence", "Line leads", "Coaches", "HR & Ops excellence"],
      },
      {
        title: "Impact",
        cells: ["Baseline", "-", "+6 pts OEE", "+$9m run-rate", "+$14m run-rate"],
      },
    ],
    current: "Pilot",
    numbered: true,
    showRowTitles: true,
    striping: "rows",
  },
  { slot: "full", grouped: true },
);

const s6 = deck.addSlide({
  kicker: "Transformation roadmap",
  title: "Pilot is on track; Columbus wave depends on the ERP cut-over in February",
  subtitle: "Integrated plan, Sep 2025 - Jun 2026",
  source: "Source: Transformation office PMO",
});
await s6.addGantt(
  {
    rangeStart: "2025-09-01",
    rangeEnd: "2026-06-30",
    today: "2025-10-15",
    showOwner: true,
    rows: [
      {
        workstream: "Wave 1 Wroclaw",
        task: "Diagnostic",
        kind: "bar",
        start: "2025-09-01",
        end: "2025-09-30",
        owner: "Plant GM",
        progress: 1,
      },
      {
        workstream: "Wave 1 Wroclaw",
        task: "Line 3 pilot",
        kind: "bar",
        start: "2025-10-01",
        end: "2025-11-30",
        owner: "Line leads",
        progress: 0.3,
      },
      {
        workstream: "Wave 1 Wroclaw",
        task: "Pilot readout",
        kind: "milestone",
        start: "2025-12-05",
      },
      {
        workstream: "Wave 2 Columbus",
        task: "ERP cut-over",
        kind: "milestone",
        start: "2026-02-02",
      },
      {
        workstream: "Wave 2 Columbus",
        task: "Lean roll-out, 8 lines",
        kind: "bar",
        start: "2026-02-09",
        end: "2026-05-15",
        owner: "Coaches",
      },
      {
        workstream: "Wave 3 Monterrey",
        task: "Diagnostic and design",
        kind: "bar",
        start: "2026-03-01",
        end: "2026-04-30",
        owner: "Ops excellence",
      },
      {
        workstream: "Wave 3 Monterrey",
        task: "Roll-out",
        kind: "bar",
        start: "2026-05-01",
        end: "2026-06-30",
        owner: "Coaches",
      },
      {
        workstream: "Enablers",
        task: "Lean academy launch",
        kind: "milestone",
        start: "2026-01-12",
      },
      {
        workstream: "Enablers",
        task: "KPI dashboard build",
        kind: "bar",
        start: "2025-10-15",
        end: "2026-01-31",
        owner: "IT",
        progress: 0.1,
      },
    ],
  },
  { slot: "full", grouped: true },
);

const s7 = deck.addSlide({
  kicker: "Network performance",
  title: "Order backlog has normalised; on-time-in-full is back above 92%",
  subtitle: "Open order backlog by region (k units) · OTIF (%)",
  source: "Source: ERP order book",
});
await s7.addStackedColumn(
  {
    series: [
      { name: "North America", color: "" },
      { name: "Europe", color: "" },
      { name: "LATAM", color: "" },
    ],
    columns: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep"].map((label, i) => ({
      label,
      values: [
        [120, 135, 150, 142, 128, 110, 98, 92, 88][i],
        [80, 86, 95, 90, 84, 76, 70, 66, 64][i],
        [30, 32, 38, 41, 37, 33, 29, 27, 26][i],
      ],
    })),
    layout: "stacked",
    area: true,
    segmentLabels: "value",
    showTotals: true,
    legendPosition: "series",
    decimals: 0,
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "left", chartTitle: "Open backlog (k units)", grouped: true },
);
await s7.addStackedColumn(
  {
    series: [{ name: "OTIF", color: "", type: "line", marker: "circle", labels: "last" }],
    columns: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep"].map((label, i) => ({
      label,
      values: [[88.5, 87.2, 85.9, 86.4, 88.1, 89.7, 91.0, 92.3, 92.8][i]],
    })),
    layout: "stacked",
    segmentLabels: "value",
    legendPosition: "none",
    decimals: 1,
    unitSuffix: "%",
    axisMin: 80,
    valueLine: { value: 92, label: "Target 92%" },
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "right", chartTitle: "OTIF (%)", grouped: true },
);

await renderDeck("ops-review", await deck.toBytes());
