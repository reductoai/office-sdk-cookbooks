import "../harness/license.ts";
import {
  DEFAULT_CLUSTERED_COLUMN,
  DEFAULT_LINE_CHART,
  DEFAULT_SCATTER,
  DEFAULT_STACKED_BAR,
  DEFAULT_STACKED_COLUMN,
  ThinkCellDeck,
} from "../../src/core/index.ts";
import { renderDeck } from "./render.ts";

const deck = await ThinkCellDeck.create({ palette: "navy", brand: "Halden Life Sciences" });

const s1 = deck.addSlide({
  kicker: "Market",
  title: "Oncology grows 8% a year to 2030, led by ADCs and bispecifics",
  subtitle: "Global oncology drug sales by modality (USD bn)",
  source: "Source: IQVIA; Evaluate Pharma; Halden analysis",
});
await s1.addStackedColumn(
  {
    ...DEFAULT_STACKED_COLUMN,
    series: [
      { name: "Small molecules", color: "" },
      { name: "Monoclonal antibodies", color: "" },
      { name: "Antibody-drug conjugates", color: "" },
      { name: "Bispecifics", color: "" },
      { name: "Cell and gene therapy", color: "" },
    ],
    columns: ["2020", "2022", "2024", "2026E", "2028E", "2030E"].map((label, i) => ({
      label,
      values: [
        [82, 90, 96, 101, 104, 106][i]!,
        [74, 88, 104, 118, 130, 140][i]!,
        [4, 8, 14, 26, 42, 60][i]!,
        [0.5, 1.5, 4, 11, 22, 36][i]!,
        [2, 4, 6, 10, 15, 21][i]!,
      ],
    })),
    showTotals: true,
    legendPosition: "series",
    cagrArrows: [{ from: "2024", to: "2030E" }],
    diffArrows: [],
    unitPrefix: "",
    unitSuffix: "",
  },
  { slot: "full", chartTitle: "USD bn", grouped: true },
);

const s2 = deck.addSlide({
  kicker: "Performance",
  title: "Immunology and rare disease offset the cardiovascular decline after LOE",
  subtitle: "Revenue growth by therapeutic area, 2024 vs 2023 (%)",
  source: "Source: Company filings; Halden analysis",
});
await s2.addStackedColumn(
  {
    ...DEFAULT_CLUSTERED_COLUMN,
    cagrArrows: [],
    orientation: "bar",
    series: [
      { name: "Halden", color: "" },
      { name: "Peer median", color: "" },
    ],
    columns: [
      { label: "Immunology", values: [18.4, 9.1] },
      { label: "Rare disease", values: [14.2, 11.5] },
      { label: "Oncology", values: [7.9, 10.8] },
      { label: "Neuroscience", values: [2.1, 4.4] },
      { label: "Vaccines", values: [-3.5, 1.2] },
      { label: "Cardiovascular and metabolic", values: [-12.8, -2.6] },
    ],
    decimals: 1,
    unitPrefix: "",
    unitSuffix: "%",
  },
  { slot: "full", grouped: true },
);

const s3 = deck.addSlide({
  kicker: "Pipeline",
  title: "Two late-stage immunology assets carry 60% of risk-adjusted pipeline value",
  subtitle: "Pipeline assets by probability of technical and regulatory success and peak sales",
  source: "Source: Halden portfolio model; BIO/Informa success rates",
});
await s3.addBubbleMatrix(
  {
    xAxisTitle: "Probability of success (%)",
    yAxisTitle: "Peak sales (USD bn)",
    xSuffix: "%",
    yPrefix: "",
    ySuffix: "",
    sizeTitle: "rNPV (USD bn)",
    sizePrefix: "",
    sizeSuffix: "",
    xSplit: 50,
    ySplit: 1.5,
    quadrants: {
      topLeft: "High-risk bets",
      topRight: "Crown jewels",
      bottomLeft: "Review or out-license",
      bottomRight: "Solid contributors",
    },
    groups: [
      { name: "Immunology", color: "" },
      { name: "Oncology", color: "" },
      { name: "Neuroscience", color: "" },
    ],
    points: [
      { label: "HLD-201 (atopic dermatitis)", x: 72, y: 3.4, size: 4.1, group: "Immunology" },
      { label: "HLD-118 (ulcerative colitis)", x: 64, y: 2.8, size: 3.0, group: "Immunology" },
      { label: "HLD-305 ADC (NSCLC)", x: 34, y: 2.6, size: 1.4, group: "Oncology" },
      { label: "HLD-322 bispecific", x: 18, y: 1.9, size: 0.6, group: "Oncology" },
      { label: "HLD-410 (Alzheimer's)", x: 9, y: 4.5, size: 0.7, group: "Neuroscience" },
      { label: "HLD-140 (lupus)", x: 41, y: 1.1, size: 0.8, group: "Immunology" },
      { label: "HLD-330 (AML)", x: 58, y: 0.6, size: 0.5, group: "Oncology" },
      { label: "HLD-415 (migraine)", x: 80, y: 0.9, size: 1.0, group: "Neuroscience" },
    ],
  },
  { slot: "full", grouped: true },
);

const s4 = deck.addSlide({
  kicker: "Pipeline",
  title: "HLD-201 files in Q2 2027 if the Phase 3 readout lands in Q3 2026",
  subtitle: "HLD-201 development and launch plan",
  source: "Source: Halden clinical operations",
});
await s4.addGantt(
  {
    rangeStart: "2025-01-01",
    rangeEnd: "2028-12-31",
    today: "2025-11-01",
    rows: [
      {
        workstream: "Clinical",
        task: "Phase 3 ADVANCE-1",
        kind: "bar",
        start: "2024-09-01",
        end: "2026-06-30",
        owner: "CRO: IQVIA",
        progress: 0.6,
      },
      {
        workstream: "Clinical",
        task: "Phase 3 ADVANCE-2",
        kind: "bar",
        start: "2025-01-15",
        end: "2026-08-31",
        owner: "CRO: ICON",
        progress: 0.45,
      },
      { workstream: "Clinical", task: "Topline readout", kind: "milestone", start: "2026-09-15" },
      {
        workstream: "Clinical",
        task: "Long-term extension study",
        kind: "bar",
        start: "2025-06-01",
        end: "2028-06-30",
      },
      {
        workstream: "Regulatory",
        task: "Submission and review",
        kind: "summary",
        start: "2026-10-01",
        end: "2028-03-31",
      },
      {
        workstream: "Regulatory",
        task: "BLA filing (FDA)",
        kind: "milestone",
        start: "2027-04-15",
      },
      {
        workstream: "Regulatory",
        task: "MAA filing (EMA)",
        kind: "milestone",
        start: "2027-06-01",
      },
      {
        workstream: "Regulatory",
        task: "FDA approval (PDUFA)",
        kind: "milestone",
        start: "2028-02-15",
      },
      {
        workstream: "Manufacturing",
        task: "Process validation (PPQ)",
        kind: "bar",
        start: "2026-01-01",
        end: "2026-12-31",
        owner: "CMO: Lonza",
      },
      {
        workstream: "Commercial",
        task: "Launch readiness",
        kind: "bar",
        start: "2027-01-01",
        end: "2028-02-15",
        owner: "US commercial",
      },
      { workstream: "Commercial", task: "US launch", kind: "milestone", start: "2028-03-01" },
    ],
  },
  { slot: "full", grouped: true },
);

const s5 = deck.addSlide({
  kicker: "Financials",
  title: "The 2027 patent cliff costs USD 3.1 bn; new launches recover two-thirds by 2030",
  subtitle: "Revenue bridge 2026 to 2030 (USD bn)",
  source: "Source: Halden long-range plan",
});
await s5.addWaterfall(
  {
    series: [{ name: "Revenue", color: "" }],
    columns: [
      { label: "2026 revenue", kind: "step", values: [14.6] },
      { label: "Cardiolex generics (LOE)", kind: "step", values: [-3.1] },
      { label: "Price erosion (IRA)", kind: "step", values: [-0.8] },
      { label: "In-market growth", kind: "step", values: [0.9] },
      { label: "HLD-201 launch", kind: "step", values: [1.4] },
      { label: "HLD-118 launch", kind: "step", values: [0.6] },
      { label: "Business development", kind: "step", values: [0.5] },
      { label: "2030 revenue", kind: "total" },
    ],
    decimals: 1,
  },
  { slot: "full", grouped: true },
);

const s6 = deck.addSlide({
  kicker: "Access",
  title: "Germany and Japan reimburse broadly; the US relies on commercial payers",
  subtitle: "Payer mix for specialty biologics by country (% of patients)",
  source: "Source: IQVIA claims; national HTA bodies",
});
await s6.addStackedColumn(
  {
    ...DEFAULT_STACKED_BAR,
    layout: "100%",
    series: [
      { name: "Public / statutory", color: "" },
      { name: "Private / commercial", color: "" },
      { name: "Patient assistance", color: "" },
      { name: "Out of pocket", color: "" },
    ],
    columns: [
      { label: "United States", values: [38, 49, 8, 5] },
      { label: "Germany", values: [88, 11, 0, 1] },
      { label: "France", values: [79, 18, 0, 3] },
      { label: "United Kingdom", values: [92, 6, 0, 2] },
      { label: "Japan", values: [85, 10, 0, 5] },
      { label: "China", values: [44, 12, 6, 38] },
    ],
    segmentLabels: "percent",
    legendPosition: "top",
    unitPrefix: "",
    unitSuffix: "",
  },
  { slot: "full", grouped: true },
);

const s7 = deck.addSlide({
  kicker: "Pricing",
  title: "Our price sits within the cost-effectiveness band set by recent approvals",
  subtitle: "Annual list price vs QALYs gained, immunology biologics",
  source: "Source: ICER reports; Halden analysis",
});
await s7.addBubbleMatrix(
  {
    ...DEFAULT_SCATTER,
    xAxisTitle: "QALYs gained vs standard of care",
    yAxisTitle: "Annual list price (USD k)",
    xSuffix: "",
    yPrefix: "$",
    ySuffix: "k",
    trendline: false,
    partitions: [{ y: [0, 75] }, { y: [0, 150] }],
    groups: [
      { name: "Approved", color: "" },
      { name: "Halden (proposed)", color: "" },
    ],
    points: [
      { label: "Dupixent", x: 0.42, y: 42, size: 1, group: "Approved" },
      { label: "Rinvoq", x: 0.5, y: 68, size: 1, group: "Approved" },
      { label: "Adbry", x: 0.3, y: 39, size: 1, group: "Approved" },
      { label: "Cibinqo", x: 0.35, y: 58, size: 1, group: "Approved" },
      { label: "Skyrizi", x: 0.61, y: 82, size: 1, group: "Approved" },
      { label: "Entyvio", x: 0.38, y: 71, size: 1, group: "Approved" },
      { label: "HLD-201", x: 0.55, y: 64, size: 1, group: "Halden (proposed)" },
    ],
  },
  { slot: "full", grouped: true },
);

const s8 = deck.addSlide({
  kicker: "Competition",
  title: "HLD-201 leads on efficacy and dosing but trails on safety data depth",
  subtitle: "Late-stage atopic dermatitis assets",
  source: "Source: ClinicalTrials.gov; company disclosures",
});
await s8.addTable(
  {
    columns: [
      { header: "Asset", kind: "text" },
      { header: "Company", kind: "text" },
      { header: "EASI-75 (%)", kind: "number", decimals: 0 },
      { header: "Dosing", kind: "text" },
      { header: "Efficacy", kind: "bar" },
      { header: "Safety data", kind: "harvey" },
      { header: "Oral", kind: "check" },
    ],
    rows: [
      ["HLD-201", "Halden", 71, "Q12W SC", 71, 0.5, false],
      ["Lebrikizumab", "Lilly", 59, "Q4W SC", 59, 0.75, false],
      ["Nemolizumab", "Galderma", 44, "Q4W SC", 44, 0.75, false],
      ["Amlitelimab", "Sanofi", 52, "Q12W SC", 52, 0.25, false],
      ["Upadacitinib", "AbbVie", 70, "Daily", 70, 1, true],
      ["Rocatinlimab", "Amgen", 48, "Q4W SC", 48, 0.5, false],
    ],
  },
  { slot: "full", grouped: true },
);

const s9 = deck.addSlide({
  kicker: "Clinical",
  title: "ADVANCE-2 enrolment runs 8 weeks behind plan; Asia sites close the gap",
  subtitle: "Cumulative patients randomized",
  source: "Source: Halden clinical operations (IRT data to Oct 2025)",
});
await s9.addStackedColumn(
  {
    ...DEFAULT_LINE_CHART,
    series: [
      { name: "Plan", color: "", type: "line", marker: "none", labels: "last" },
      { name: "Actual", color: "", type: "line", marker: "circle", labels: "last" },
      { name: "Forecast with Asia sites", color: "", type: "line", marker: "none", labels: "last" },
    ],
    columns: [
      "Jan",
      "Feb",
      "Mar",
      "Apr",
      "May",
      "Jun",
      "Jul",
      "Aug",
      "Sep",
      "Oct",
      "Nov",
      "Dec",
    ].map((label, i) => ({
      label,
      values: [
        [20, 60, 110, 170, 240, 320, 400, 480, 560, 640, 720, 800][i]!,
        [12, 41, 80, 128, 181, 240, 298, 362, 431, 505, null, null][i]!,
        [null, null, null, null, null, null, null, null, null, 505, 610, 735][i]!,
      ],
    })),
    unitPrefix: "",
    unitSuffix: "",
    decimals: 0,
  },
  { slot: "full", chartTitle: "Patients", grouped: true },
);

const s10 = deck.addSlide({
  kicker: "R&D",
  title: "Late-stage trials absorb 58% of R&D spend",
  subtitle: "R&D spend by phase, 2024 (USD m)",
  source: "Source: Halden finance",
});
await s10.addPie(
  {
    slices: [
      { label: "Discovery", value: 420 },
      { label: "Phase 1", value: 310 },
      { label: "Phase 2", value: 520 },
      { label: "Phase 3", value: 1480 },
      { label: "Life-cycle management", value: 190 },
      { label: "Medical affairs", value: 140 },
    ],
    holePct: 55,
    labelContent: "both",
    categories: "outside",
    title: "USD 3.1 bn",
    unitPrefix: "",
    unitSuffix: "",
  },
  { slot: "left", grouped: true },
);
await s10.addStackedColumn(
  {
    ...DEFAULT_STACKED_COLUMN,
    cagrArrows: [],
    diffArrows: [],
    layout: "100%",
    series: [
      { name: "Discovery", color: "" },
      { name: "Early clinical", color: "" },
      { name: "Late clinical", color: "" },
    ],
    columns: [
      { label: "Halden", values: [14, 27, 59] },
      { label: "Peer A", values: [18, 30, 52] },
      { label: "Peer B", values: [22, 33, 45] },
    ],
    segmentLabels: "percent",
    legendPosition: "series",
  },
  { slot: "right", chartTitle: "Peer split (%)", grouped: true },
);

const s11 = deck.addSlide({
  kicker: "Launch",
  title: "Launch readiness runs in four waves from medical education to patient access",
  subtitle: "HLD-201 US launch sequence",
  source: "Source: Halden commercial excellence",
});
await s11.addProcessFlow(
  {
    steps: [
      { label: "Disease awareness" },
      { label: "Medical education" },
      { label: "Market access" },
      { label: "Launch" },
      { label: "Patient support" },
    ],
    groups: [
      { label: "Pre-approval", from: "Disease awareness", to: "Market access" },
      { label: "Post-approval", from: "Launch", to: "Patient support" },
    ],
    current: "Market access",
    rows: [
      {
        title: "Activities",
        cells: [
          "Unbranded campaign on moderate-to-severe atopic dermatitis burden",
          "KOL advisory boards; congress symposia at AAD and EADV",
          "Payer value dossier; ICER engagement; contracting with top 5 PBMs",
          "Field force of 180 reps; speaker programs",
          "Hub services, copay card and nurse educators",
        ],
      },
      {
        title: "Owner",
        cells: ["Marketing", "Medical affairs", "Market access", "Sales", "Patient services"],
      },
    ],
  },
  { slot: "full", grouped: true },
);

const s12 = deck.addSlide({
  kicker: "Market",
  title: "The US is 58% of the atopic dermatitis biologics market; Japan grows fastest",
  subtitle: "Atopic dermatitis advanced therapy market by region and class (USD bn, 2024)",
  source: "Source: Evaluate Pharma; Halden analysis",
});
await s12.addMekko(
  {
    series: [
      { name: "IL-4/IL-13", color: "" },
      { name: "IL-13", color: "" },
      { name: "JAK inhibitors", color: "" },
      { name: "Other", color: "" },
    ],
    columns: [
      { label: "United States", values: [9.8, 1.1, 1.6, 0.3] },
      { label: "EU-5", values: [3.1, 0.6, 1.2, 0.2] },
      { label: "Japan", values: [1.5, 0.2, 0.6, 0.1] },
      { label: "China", values: [0.8, 0.05, 0.3, 0.1] },
      { label: "Rest of world", values: [0.9, 0.1, 0.3, 0.1] },
    ],
    decimals: 1,
    unitPrefix: "",
    unitSuffix: "",
  },
  { slot: "full", grouped: true },
);

await renderDeck("pharma", await deck.toBytes());
