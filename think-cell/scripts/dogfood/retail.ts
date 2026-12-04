import "../harness/license.ts";
import { ThinkCellDeck } from "../../src/core/index.ts";
import { renderDeck } from "./render.ts";

const deck = await ThinkCellDeck.create({ palette: "navy", brand: "Harvest & Co. Retail" });

const s1 = deck.addSlide({
  kicker: "Market",
  title: "Private label and discounters captured 60% of category growth since 2019",
  subtitle: "US grocery sales by channel and format ($bn)",
  source: "Source: Circana POS data; Harvest & Co. analysis",
});
await s1.addMekko(
  {
    series: [
      { name: "National brands", color: "" },
      { name: "Private label", color: "" },
      { name: "Regional brands", color: "" },
      { name: "Fresh / unbranded", color: "" },
    ],
    columns: [
      { label: "Supermarkets", values: [182, 74, 38, 96] },
      { label: "Mass merchants", values: [141, 66, 12, 40] },
      { label: "Discounters", values: [22, 71, 4, 18] },
      { label: "Club stores", values: [48, 39, 3, 22] },
      { label: "E-commerce", values: [31, 9, 2, 5] },
      { label: "Convenience", values: [18, 2, 3, 1] },
    ],
    unitPrefix: "$",
    unitSuffix: "bn",
  },
  { slot: "full", grouped: true },
);

const s2 = deck.addSlide({
  kicker: "Market",
  title: "Discounters and e-commerce are the only channels growing above 6% p.a.",
  subtitle: "Channel sales ($bn) · Share of shoppers who switched primary store in 2024 (%)",
  source: "Source: Circana; Harvest & Co. shopper survey (n=4,200)",
});
await s2.addStackedColumn(
  {
    series: [
      { name: "Supermarkets", color: "" },
      { name: "Mass merchants", color: "" },
      { name: "Discounters", color: "" },
      { name: "E-commerce", color: "" },
    ],
    columns: ["2019", "2020", "2021", "2022", "2023", "2024"].map((label, i) => ({
      label,
      values: [
        [352, 388, 371, 378, 384, 390][i],
        [228, 251, 247, 252, 256, 259][i],
        [78, 86, 90, 101, 108, 115][i],
        [21, 38, 41, 44, 45, 47][i],
      ],
    })),
    layout: "stacked",
    segmentLabels: "value",
    showTotals: true,
    legendPosition: "series",
    decimals: 0,
    cagrArrows: [{ from: "2019", to: "2024" }],
    diffArrows: [],
  },
  { slot: "left", chartTitle: "Sales by channel ($bn)", grouped: true },
);
await s2.addStackedColumn(
  {
    series: [{ name: "Switched", color: "" }],
    columns: [
      { label: "Gen Z", values: [38] },
      { label: "Millennials", values: [31] },
      { label: "Gen X", values: [22] },
      { label: "Boomers", values: [14] },
    ],
    layout: "stacked",
    orientation: "bar",
    segmentLabels: "value",
    legendPosition: "none",
    decimals: 0,
    unitSuffix: "%",
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "right", chartTitle: "Switched primary store (%)", grouped: true },
);

const s3 = deck.addSlide({
  kicker: "Shopper",
  title: "Price is now the top switching driver for every income band",
  subtitle: "Primary reason for switching store, by household income (% of switchers)",
  source: "Source: Harvest & Co. shopper survey (n=1,130 switchers)",
});
await s3.addStackedColumn(
  {
    series: [
      { name: "Lower prices", color: "" },
      { name: "Promotions / loyalty", color: "" },
      { name: "Assortment", color: "" },
      { name: "Convenience / location", color: "" },
      { name: "Store experience", color: "" },
    ],
    columns: [
      { label: "<$50k", values: [46, 21, 9, 17, 7] },
      { label: "$50-100k", values: [39, 19, 14, 19, 9] },
      { label: "$100-150k", values: [31, 16, 20, 21, 12] },
      { label: ">$150k", values: [24, 12, 26, 22, 16] },
    ],
    layout: "100%",
    orientation: "bar",
    segmentLabels: "value",
    legendPosition: "top",
    decimals: 0,
    unitSuffix: "%",
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "full", grouped: true },
);

const s4 = deck.addSlide({
  kicker: "Competition",
  title: "Harvest & Co. is priced like a premium player but earns a value-player margin",
  subtitle: "Price index vs. EBIT margin, top 10 US grocers, FY24",
  source: "Source: Company filings; Harvest & Co. basket price checks (n=120 SKUs)",
});
await s4.addBubbleMatrix(
  {
    kind: "scatter",
    xAxisTitle: "Basket price index (market = 100)",
    yAxisTitle: "EBIT margin (%)",
    ySuffix: "%",
    trendline: true,
    groups: [
      { name: "Traditional", color: "" },
      { name: "Discount", color: "" },
      { name: "Harvest & Co.", color: "#C00000" },
    ],
    points: [
      { label: "Harvest & Co.", x: 108, y: 2.1, size: 1, group: "Harvest & Co." },
      { label: "Kingfield Markets", x: 104, y: 3.4, size: 1, group: "Traditional" },
      { label: "Pinecrest", x: 111, y: 4.6, size: 1, group: "Traditional" },
      { label: "MetroFresh", x: 102, y: 2.9, size: 1, group: "Traditional" },
      { label: "Southern Pantry Supermarkets", x: 99, y: 2.6, size: 1, group: "Traditional" },
      { label: "Greenleaf Organic", x: 124, y: 5.8, size: 1, group: "Traditional" },
      { label: "ValueWay", x: 86, y: 3.9, size: 1, group: "Discount" },
      { label: "PennySaver", x: 82, y: 4.3, size: 1, group: "Discount" },
      { label: "BudgetBox", x: 89, y: 3.1, size: 1, group: "Discount" },
      { label: "Thrifty Mart", x: 91, y: 2.4, size: 1, group: "Discount" },
    ],
  },
  { slot: "full", grouped: true },
);

const s5 = deck.addSlide({
  kicker: "Economics",
  title: "Private label mix and shrink explain most of the 1.7pt margin gap to peers",
  subtitle: "EBIT margin sensitivity to key levers (%) · Category scorecard",
  source: "Source: Harvest & Co. finance; peer benchmarks",
});
await s5.addTornado(
  {
    mode: "tornado",
    base: 2.1,
    leftSeries: { name: "Downside", color: "" },
    rightSeries: { name: "Upside", color: "" },
    unitSuffix: "%",
    decimals: 1,
    rows: [
      { label: "Private label mix (18% to 28%)", left: 1.8, right: 3.0 },
      { label: "Shrink (-50bp / +50bp)", left: 1.6, right: 2.6 },
      { label: "Labor productivity", left: 1.7, right: 2.5 },
      { label: "Promo depth", left: 1.9, right: 2.4 },
      { label: "Energy cost", left: 2.0, right: 2.2 },
    ],
  },
  { slot: "left", chartTitle: "EBIT margin sensitivity", grouped: true },
);
await s5.addTable(
  {
    columns: [
      { header: "Category", kind: "text" },
      { header: "Sales ($m)", kind: "number", decimals: 0 },
      { header: "PL share", kind: "number", suffix: "%", decimals: 0 },
      { header: "Growth", kind: "bar" },
      { header: "Assortment fit", kind: "harvey" },
      { header: "Priority", kind: "check" },
    ],
    rows: [
      ["Fresh produce", 1840, 4, 6.2, 0.75, true],
      ["Dairy & eggs", 1210, 31, 3.1, 0.5, true],
      ["Center store dry goods", 2460, 22, 1.4, 0.25, true],
      ["Frozen", 890, 19, 4.8, 0.5, false],
      ["Health & beauty", 640, 12, -1.2, 0.25, false],
      ["Household", 720, 27, 0.8, 1, false],
    ],
    accentColor: "",
    barColor: "",
  },
  { slot: "right", chartTitle: "Category scorecard", grouped: true },
);

const s6 = deck.addSlide({
  kicker: "Plan",
  title: "Plan lifts EBIT margin to 3.8% by FY28 while holding price index at 104",
  subtitle:
    "Revenue ($bn) and EBIT margin (%) · Like-for-like sales growth by quarter vs. peers (%)",
  source: "Source: Harvest & Co. strategic plan",
});
await s6.addStackedColumn(
  {
    series: [
      { name: "Core stores", color: "" },
      { name: "New formats", color: "" },
      { name: "Digital", color: "" },
      {
        name: "EBIT margin",
        color: "#C00000",
        type: "line",
        marker: "circle",
        labels: "all",
        axis: "secondary",
      },
    ],
    columns: ["FY24", "FY25", "FY26", "FY27", "FY28"].map((label, i) => ({
      label,
      values: [
        [7.4, 7.6, 7.8, 8.0, 8.2][i],
        [0.2, 0.5, 0.9, 1.3, 1.7][i],
        [0.5, 0.7, 0.9, 1.2, 1.5][i],
        [2.1, 2.5, 3.0, 3.4, 3.8][i],
      ],
    })),
    layout: "stacked",
    segmentLabels: "value",
    showTotals: true,
    legendPosition: "top",
    decimals: 1,
    secondaryUnit: { suffix: "%", decimals: 1 },
    cagrArrows: [{ from: "FY24", to: "FY28" }],
    diffArrows: [],
  },
  { slot: "left", chartTitle: "Revenue ($bn)", grouped: true },
);
await s6.addStackedColumn(
  {
    series: [
      { name: "Harvest & Co.", color: "" },
      { name: "Peer median", color: "" },
    ],
    columns: ["Q1 24", "Q2 24", "Q3 24", "Q4 24", "Q1 25"].map((label, i) => ({
      label,
      values: [[1.2, -0.4, 0.8, 2.1, 2.6][i], [2.4, 2.1, 1.9, 2.2, 2.0][i]],
    })),
    layout: "clustered",
    segmentLabels: "value",
    legendPosition: "top",
    decimals: 1,
    unitSuffix: "%",
    cagrArrows: [],
    diffArrows: [],
  },
  { slot: "right", chartTitle: "LFL sales growth (%)", grouped: true },
);

await renderDeck("retail", await deck.toBytes());
