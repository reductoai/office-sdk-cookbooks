import "../harness/license.ts";
import {
  DEFAULT_AREA_CHART,
  DEFAULT_AREA_100_CHART,
  DEFAULT_COMBO_CHART,
  DEFAULT_FOOTBALL_FIELD,
  DEFAULT_LINE_CHART,
  ThinkCellDeck,
} from "../../src/core/index.ts";
import { renderDeck } from "./render.ts";

const deck = await ThinkCellDeck.create({ palette: "navy", brand: "Meridian Energy Advisors" });
const years = ["2020", "2022", "2024", "2026E", "2028E", "2030E", "2035E", "2040E"];

const s1 = deck.addSlide({
  kicker: "Outlook",
  title: "Renewables overtake gas as the largest source of European power by 2028",
  subtitle: "EU-27 electricity generation by source (TWh)",
  source: "Source: Ember; ENTSO-E; Meridian Base Case 2025",
});
await s1.addStackedColumn(
  {
    ...DEFAULT_AREA_CHART,
    series: [
      { name: "Coal and lignite", color: "" },
      { name: "Natural gas", color: "" },
      { name: "Nuclear", color: "" },
      { name: "Hydro", color: "" },
      { name: "Wind (onshore and offshore)", color: "" },
      { name: "Solar PV", color: "" },
    ],
    columns: years.map((label, i) => ({
      label,
      values: [
        [440, 447, 320, 230, 140, 80, 20, 0][i]!,
        [540, 557, 460, 420, 380, 330, 240, 150][i]!,
        [683, 613, 649, 640, 630, 620, 600, 590][i]!,
        [347, 283, 370, 360, 360, 365, 370, 370][i]!,
        [397, 420, 477, 560, 660, 780, 1050, 1300][i]!,
        [144, 203, 304, 400, 500, 610, 850, 1050][i]!,
      ],
    })),
    unitPrefix: "",
    unitSuffix: "",
  },
  { slot: "full", chartTitle: "Generation (TWh)", grouped: true },
);

const s2 = deck.addSlide({
  kicker: "Outlook",
  title: "Wind and solar reach two-thirds of the mix by 2040 while coal exits by 2038",
  subtitle: "Share of EU-27 generation by source (%)",
  source: "Source: Ember; Meridian Base Case 2025",
});
await s2.addStackedColumn(
  {
    ...DEFAULT_AREA_100_CHART,
    series: [
      { name: "Fossil", color: "" },
      { name: "Nuclear", color: "" },
      { name: "Hydro", color: "" },
      { name: "Wind", color: "" },
      { name: "Solar", color: "" },
    ],
    columns: years.map((label, i) => ({
      label,
      values: [
        [980, 1004, 780, 650, 520, 410, 260, 150][i]!,
        [683, 613, 649, 640, 630, 620, 600, 590][i]!,
        [347, 283, 370, 360, 360, 365, 370, 370][i]!,
        [397, 420, 477, 560, 660, 780, 1050, 1300][i]!,
        [144, 203, 304, 400, 500, 610, 850, 1050][i]!,
      ],
    })),
  },
  { slot: "full", grouped: true },
);

const s3 = deck.addSlide({
  kicker: "Prices",
  title: "Wholesale prices settle at 70-85 EUR/MWh, double the pre-crisis level",
  subtitle: "Baseload day-ahead price, annual average (EUR/MWh)",
  source: "Source: EEX; Nord Pool; Meridian price model",
});
await s3.addStackedColumn(
  {
    ...DEFAULT_LINE_CHART,
    series: [
      { name: "Germany", color: "", type: "line", marker: "circle", labels: "last" },
      { name: "France", color: "", type: "line", marker: "square", labels: "last" },
      { name: "Spain", color: "", type: "line", marker: "triangle", labels: "last" },
      {
        name: "Nordics (system price)",
        color: "",
        type: "line",
        marker: "diamond",
        labels: "last",
      },
      { name: "Italy (PUN)", color: "", type: "line", marker: "circle", labels: "last" },
    ],
    columns: [
      "2019",
      "2020",
      "2021",
      "2022",
      "2023",
      "2024",
      "2025E",
      "2026E",
      "2027E",
      "2028E",
    ].map((label, i) => ({
      label,
      values: [
        [38, 30, 97, 235, 95, 78, 82, 80, 76, 74][i]!,
        [39, 32, 109, 276, 97, 58, 66, 70, 71, 72][i]!,
        [48, 34, 112, 168, 87, 63, 62, 58, 55, 52][i]!,
        [39, 11, 62, 136, 56, 36, 40, 42, 44, 45][i]!,
        [52, 39, 125, 304, 127, 108, 110, 98, 92, 88][i]!,
      ],
    })),
    unitPrefix: "",
    unitSuffix: "",
    decimals: 0,
  },
  { slot: "full", chartTitle: "EUR/MWh", grouped: true },
);

const s4 = deck.addSlide({
  kicker: "Economics",
  title: "Offshore wind LCOE rose 30% since 2021 on rates and turbine costs",
  subtitle: "Levelized cost of electricity bridge, North Sea offshore wind (EUR/MWh)",
  source: "Source: Developer disclosures; Meridian LCOE model",
});
await s4.addWaterfall(
  {
    series: [{ name: "LCOE", color: "" }],
    columns: [
      { label: "2021 LCOE", kind: "step", values: [54] },
      { label: "Cost of capital (+250 bp)", kind: "step", values: [11] },
      { label: "Turbine prices", kind: "step", values: [6] },
      { label: "Installation vessels", kind: "step", values: [3] },
      { label: "Larger turbines (15 MW)", kind: "step", values: [-4] },
      { label: "Capacity factor uplift", kind: "step", values: [-2.5] },
      { label: "O&M efficiencies", kind: "step", values: [-1.5] },
      { label: "2024 LCOE", kind: "total" },
    ],
    decimals: 1,
  },
  { slot: "full", grouped: true },
);

const s5 = deck.addSlide({
  kicker: "Valuation",
  title: "Our DCF supports EUR 14-17 per share, above trading comps and the current offer",
  subtitle: "Implied value per share (EUR)",
  source: "Source: Capital IQ; Meridian analysis",
});
await s5.addStackedColumn(
  {
    ...DEFAULT_FOOTBALL_FIELD,
    series: [
      { name: "Low", color: "", type: "line", lineStyle: "none", labels: "all" },
      { name: "High", color: "", type: "line", lineStyle: "none", labels: "all" },
    ],
    columns: [
      { label: "52-week trading range", values: [9.8, 13.6] },
      { label: "Broker targets (n=14)", values: [11.5, 16.0] },
      { label: "Trading comps (EV/EBITDA 9-11x)", values: [10.9, 13.8] },
      { label: "Precedent transactions", values: [12.6, 17.4] },
      { label: "DCF (WACC 6.5-7.5%)", values: [14.1, 17.2] },
      { label: "Sum-of-the-parts", values: [13.2, 16.5] },
    ],
    axisMin: 8,
    decimals: 1,
    errorBars: [{ from: "Low", to: "High", weight: 16, color: "" }],
    valueLine: { value: 12.4, label: "Offer EUR 12.40", color: "" },
  },
  { slot: "full", grouped: true },
);

const s6 = deck.addSlide({
  kicker: "Portfolio",
  title: "Capacity additions accelerate; margins hold above 30% through the build-out",
  subtitle: "Installed capacity by technology (GW) and EBITDA margin (%)",
  source: "Source: Company filings; Meridian analysis",
});
await s6.addStackedColumn(
  {
    ...DEFAULT_COMBO_CHART,
    series: [
      { name: "Onshore wind", color: "" },
      { name: "Offshore wind", color: "" },
      { name: "Solar", color: "" },
      { name: "Battery storage", color: "" },
      {
        name: "EBITDA margin",
        color: "",
        type: "line",
        axis: "secondary",
        marker: "circle",
        labels: "all",
      },
    ],
    columns: ["2022", "2023", "2024", "2025E", "2026E", "2027E"].map((label, i) => ({
      label,
      values: [
        [8.1, 8.6, 9.2, 9.9, 10.5, 11.0][i]!,
        [2.4, 2.9, 3.5, 4.6, 5.8, 7.2][i]!,
        [1.2, 2.0, 3.1, 4.4, 5.9, 7.5][i]!,
        [0.1, 0.3, 0.8, 1.5, 2.4, 3.6][i]!,
        [34, 31, 32, 33, 35, 36][i]!,
      ],
    })),
    decimals: 1,
    unitPrefix: "",
    unitSuffix: "",
  },
  { slot: "full", chartTitle: "GW", grouped: true },
);

const s7 = deck.addSlide({
  kicker: "Project",
  title: "IRR is most sensitive to power price and capex; a 10% price drop cuts 1.6 pp",
  subtitle: "Project IRR sensitivity, Baltic Wind 1.2 GW (base case 8.4%, pp change)",
  source: "Source: Meridian project finance model",
});
await s7.addTornado(
  {
    mode: "tornado",
    leftSeries: { name: "Downside", color: "" },
    rightSeries: { name: "Upside", color: "" },
    rows: [
      { label: "Capture price (+/-10%)", left: -1.6, right: 1.5 },
      { label: "Capex (+/-10%)", left: -1.2, right: 1.3 },
      { label: "Capacity factor (+/-2 pp)", left: -0.9, right: 0.9 },
      { label: "Cost of debt (+/-100 bp)", left: -0.6, right: 0.5 },
      { label: "Opex (+/-10%)", left: -0.4, right: 0.4 },
      { label: "Construction delay (6 months)", left: -0.5, right: 0 },
      { label: "Curtailment", left: -0.3, right: 0.1 },
    ],
  },
  { slot: "full", grouped: true },
);

const s8 = deck.addSlide({
  kicker: "Earnings",
  title: "Hedging losses and impairments turned 2023 net income negative",
  subtitle: "Net income bridge, 2022 to 2023 (EUR m)",
  source: "Source: Annual reports; Meridian analysis",
});
await s8.addWaterfall(
  {
    series: [{ name: "Net income", color: "" }],
    columns: [
      { label: "2022 net income", kind: "step", values: [420] },
      { label: "Lower generation margin", kind: "step", values: [-310] },
      { label: "Hedging losses", kind: "step", values: [-280] },
      { label: "Impairments (offshore)", kind: "step", values: [-190] },
      { label: "Trading gains", kind: "step", values: [95] },
      { label: "Tax", kind: "step", values: [60] },
      { label: "2023 net income", kind: "total" },
    ],
  },
  { slot: "full", grouped: true },
);

const s9 = deck.addSlide({
  kicker: "Market",
  title: "Three utilities hold half of the German retail market; challengers lead in green tariffs",
  subtitle: "German residential electricity market by supplier and tariff type (TWh, 2024)",
  source: "Source: BNetzA monitoring report; Meridian analysis",
});
await s9.addMekko(
  {
    series: [
      { name: "Basic supply", color: "" },
      { name: "Fixed-term", color: "" },
      { name: "Green tariff", color: "" },
      { name: "Dynamic tariff", color: "" },
    ],
    columns: [
      { label: "E.ON", values: [18, 12, 6, 0.5] },
      { label: "EnBW", values: [9, 7, 3, 0.2] },
      { label: "Vattenfall", values: [5, 5, 3, 0.3] },
      { label: "Municipal utilities", values: [22, 10, 6, 0.4] },
      { label: "Challengers", values: [1, 6, 9, 1.8] },
      { label: "Other", values: [3, 2, 1, 0.1] },
    ],
    unitPrefix: "",
    unitSuffix: "",
  },
  { slot: "full", grouped: true },
);

const s10 = deck.addSlide({
  kicker: "Plan",
  title: "First power in Q3 2027 depends on cable delivery and the 2026 installation window",
  subtitle: "Baltic Wind 1.2 GW master schedule",
  source: "Source: Project management office",
});
await s10.addGantt(
  {
    rangeStart: "2025-01-01",
    rangeEnd: "2028-06-30",
    today: "2025-09-15",
    rows: [
      {
        workstream: "Development",
        task: "Final investment decision",
        kind: "milestone",
        start: "2025-06-30",
      },
      {
        workstream: "Development",
        task: "Grid connection agreement",
        kind: "bar",
        start: "2025-01-15",
        end: "2025-11-30",
        owner: "TSO",
        progress: 0.7,
      },
      {
        workstream: "Procurement",
        task: "Turbine supply (84 x 14 MW)",
        kind: "bar",
        start: "2025-07-01",
        end: "2027-03-31",
        owner: "Siemens Gamesa",
      },
      {
        workstream: "Procurement",
        task: "Export cable manufacture",
        kind: "bar",
        start: "2025-09-01",
        end: "2026-12-31",
        owner: "NKT",
      },
      {
        workstream: "Procurement",
        task: "Monopiles and transition pieces",
        kind: "bar",
        start: "2025-08-01",
        end: "2026-09-30",
        owner: "Sif",
      },
      {
        workstream: "Construction",
        task: "Offshore installation",
        kind: "summary",
        start: "2026-04-01",
        end: "2027-10-31",
      },
      {
        workstream: "Construction",
        task: "Foundation installation",
        kind: "bar",
        start: "2026-04-01",
        end: "2026-09-30",
        owner: "Van Oord",
      },
      {
        workstream: "Construction",
        task: "Cable lay and burial",
        kind: "bar",
        start: "2026-07-01",
        end: "2027-03-31",
        owner: "NKT",
      },
      {
        workstream: "Construction",
        task: "Turbine installation",
        kind: "bar",
        start: "2027-03-01",
        end: "2027-10-31",
        owner: "Cadeler",
      },
      { workstream: "Commissioning", task: "First power", kind: "milestone", start: "2027-09-15" },
      {
        workstream: "Commissioning",
        task: "Commercial operation date",
        kind: "milestone",
        start: "2028-01-31",
      },
    ],
  },
  { slot: "full", grouped: true },
);

await renderDeck("energy", await deck.toBytes());
