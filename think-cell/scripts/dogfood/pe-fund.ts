import "../harness/license.ts";
import { ThinkCellDeck } from "../../src/core/index.ts";
import { renderDeck } from "./render.ts";

const deck = await ThinkCellDeck.create({ palette: "navy", brand: "Harbor Peak Capital" });

const s1 = deck.addSlide({
  kicker: "Fund III overview",
  title: "Fund III is 78% deployed with a 2.1x gross MOIC across 11 platform investments",
  subtitle: "Capital called and distributed by year ($m) · Value by investment status",
  source: "Source: Fund administrator, Q4 2024 capital account statements",
});
await s1.addStackedColumn(
  {
    series: [
      { name: "Capital called", color: "" },
      { name: "Distributions", color: "" },
      { name: "Net cash flow", color: "", type: "line", marker: "circle" },
    ],
    columns: ["2019", "2020", "2021", "2022", "2023", "2024"].map((label, i) => {
      const called = [-180, -240, -310, -150, -90, -40][i];
      const dist = [0, 15, 60, 140, 260, 410][i];
      return { label, values: [called, dist, called + dist] };
    }),
    layout: "clustered",
    segmentLabels: "value",
    legendPosition: "top",
    legendLayout: "row",
    decimals: 0,
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "left", chartTitle: "Fund cash flows ($m)", grouped: true },
);
await s1.addPie(
  {
    slices: [
      { label: "Realized", value: 640 },
      { label: "Partially realized", value: 410 },
      { label: "Unrealized - marked up", value: 1180 },
      { label: "Unrealized - at cost", value: 230 },
      { label: "Written down", value: 45 },
    ],
    holePct: 55,
    title: "$2.5bn",
  },
  { slot: "right", chartTitle: "Total value by status ($m)", grouped: true },
);

const s2 = deck.addSlide({
  kicker: "Value creation",
  title: "EBITDA growth drove 70% of value creation; multiple expansion added only 0.3x",
  subtitle: "Value creation bridge, Fund III realized and unrealized ($m)",
  source: "Source: Portfolio company financials; Harbor Peak analysis",
});
await s2.addWaterfall(
  {
    series: [{ name: "Value", color: "" }],
    columns: [
      { label: "Equity invested", kind: "step", values: [1470] },
      { label: "Revenue growth", kind: "step", values: [620] },
      { label: "Margin expansion", kind: "step", values: [310] },
      { label: "Multiple expansion", kind: "step", values: [240] },
      { label: "Net debt paydown", kind: "step", values: [180] },
      { label: "Fees and carry leakage", kind: "step", values: [-315] },
      { label: "Total value", kind: "total" },
    ],
  },
  { slot: "full", grouped: true },
);

const s3 = deck.addSlide({
  kicker: "Market",
  title:
    "Specialty distribution is a $42bn market; top three players hold under 20% in every segment",
  subtitle: "US specialty distribution market by end segment and player, 2024 ($bn)",
  source: "Source: IBISWorld, company filings, expert interviews",
});
await s3.addMekko(
  {
    series: [
      { name: "Leader A", color: "" },
      { name: "Leader B", color: "" },
      { name: "Leader C", color: "" },
      { name: "Regional players", color: "" },
      { name: "Long tail", color: "" },
    ],
    columns: [
      { label: "Food service", values: [2.1, 1.4, 0.9, 4.2, 6.8] },
      { label: "Healthcare", values: [1.2, 1.1, 0.4, 2.6, 4.1] },
      { label: "Industrial MRO", values: [0.9, 0.6, 0.7, 2.2, 3.4] },
      { label: "Janitorial", values: [0.5, 0.3, 0.2, 1.1, 2.3] },
      { label: "Packaging", values: [0.3, 0.4, 0.2, 0.9, 1.6] },
      { label: "Other", values: [0.1, 0.1, 0.1, 0.4, 0.9] },
    ],
    unitPrefix: "$",
    unitSuffix: "bn",
  },
  { slot: "full", grouped: true },
);

const s4 = deck.addSlide({
  kicker: "Portfolio",
  title: "Four companies sit in the top-right quadrant; two need operational intervention",
  subtitle: "Revenue growth vs EBITDA margin, bubble size = current equity value",
  source: "Source: Q4 2024 portfolio reporting",
});
await s4.addBubbleMatrix(
  {
    xAxisTitle: "Revenue growth (%)",
    yAxisTitle: "EBITDA margin (%)",
    xSuffix: "%",
    ySuffix: "%",
    sizeTitle: "Equity value ($m)",
    xSplit: 10,
    ySplit: 18,
    quadrants: {
      topRight: "Compounders",
      topLeft: "Cash cows",
      bottomRight: "Scale-ups",
      bottomLeft: "Fix or exit",
    },
    groups: [
      { name: "Healthcare", color: "" },
      { name: "Industrials", color: "" },
      { name: "Software", color: "" },
    ],
    points: [
      { label: "MedSupply Co", x: 14, y: 22, size: 320, group: "Healthcare" },
      { label: "CareLink", x: 8, y: 26, size: 210, group: "Healthcare" },
      { label: "DentalOne", x: 18, y: 15, size: 140, group: "Healthcare" },
      { label: "Precision Parts", x: 4, y: 12, size: 180, group: "Industrials" },
      { label: "FlowTech", x: 11, y: 19, size: 260, group: "Industrials" },
      { label: "Allied Packaging", x: -2, y: 9, size: 90, group: "Industrials" },
      { label: "LedgerSoft", x: 28, y: 31, size: 410, group: "Software" },
      { label: "Routewise", x: 35, y: 8, size: 120, group: "Software" },
      { label: "Insightly Analytics", x: 21, y: 24, size: 230, group: "Software" },
      { label: "ShipTrack", x: 6, y: 17, size: 75, group: "Software" },
      { label: "Northgate Foods", x: 3, y: 21, size: 160, group: "Industrials" },
    ],
  },
  { slot: "full", grouped: true },
);

const s5 = deck.addSlide({
  kicker: "Exit case",
  title:
    "Exit multiple and EBITDA delivery dominate the LedgerSoft return; leverage matters little",
  subtitle: "Sensitivity of LedgerSoft gross MOIC to key assumptions (base case 3.2x)",
  source: "Source: Deal model v14",
});
await s5.addTornado(
  {
    mode: "tornado",
    base: 3.2,
    leftSeries: { name: "Downside", color: "" },
    rightSeries: { name: "Upside", color: "" },
    unitSuffix: "x",
    decimals: 1,
    rows: [
      { label: "Exit multiple (14x-18x)", left: 2.5, right: 3.9 },
      { label: "2027 EBITDA (+/-15%)", left: 2.6, right: 3.8 },
      { label: "Revenue growth", left: 2.8, right: 3.5 },
      { label: "Exit timing (4-6 yrs)", left: 2.9, right: 3.4 },
      { label: "Net retention", left: 3.0, right: 3.4 },
      { label: "Leverage at entry", left: 3.1, right: 3.3 },
    ],
  },
  { slot: "left", chartTitle: "MOIC sensitivity", grouped: true },
);
await s5.addTable(
  {
    columns: [
      { header: "Company", kind: "text" },
      { header: "Invested ($m)", kind: "number", decimals: 0 },
      { header: "MOIC", kind: "number", suffix: "x", decimals: 1 },
      { header: "Plan progress", kind: "harvey" },
      { header: "Exit ready", kind: "check" },
    ],
    rows: [
      ["LedgerSoft", 130, 3.2, 0.75, true],
      ["MedSupply Co", 145, 2.2, 0.5, true],
      ["FlowTech", 120, 2.1, 0.5, false],
      ["Insightly Analytics", 95, 2.4, 0.25, false],
      ["CareLink", 110, 1.9, 1, true],
      ["Allied Packaging", 80, 0.9, 0, false],
    ],
    accentColor: "",
    barColor: "",
  },
  { slot: "right", chartTitle: "Exit pipeline", grouped: true },
);

const s6 = deck.addSlide({
  kicker: "LP base",
  title: "Pensions remain the anchor; family office commitments doubled in Fund III",
  subtitle: "LP commitments by investor type and fund ($m)",
  source: "Source: Investor relations",
});
await s6.addStackedColumn(
  {
    series: [
      { name: "Public pensions", color: "" },
      { name: "Insurance", color: "" },
      { name: "Endowments and foundations", color: "" },
      { name: "Family offices", color: "" },
      { name: "Fund of funds", color: "" },
    ],
    columns: [
      { label: "Fund I (2014)", values: [180, 90, 60, 40, 80] },
      { label: "Fund II (2017)", values: [380, 160, 110, 85, 120] },
      { label: "Fund III (2019)", values: [620, 240, 190, 175, 105] },
      { label: "Fund IV (target)", values: [800, 300, 250, 300, 100] },
    ],
    layout: "100%",
    segmentLabels: "value",
    showTotals: true,
    legendPosition: "series",
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "full", grouped: true },
);

await renderDeck("pe-fund", await deck.toBytes());
