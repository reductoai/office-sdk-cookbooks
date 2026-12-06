import {
  DEFAULT_TABLE,
  DEFAULT_LOGO_WALL,
  DEFAULT_TICK_MATRIX,
  DEFAULT_TRENDS_TABLE,
  DEFAULT_VALUE_CHAIN,
  DEFAULT_BUBBLE_MATRIX,
  DEFAULT_SCATTER,
  DEFAULT_GANTT,
  DEFAULT_MEKKO,
  DEFAULT_PIE,
  DEFAULT_PROCESS_FLOW,
  DEFAULT_SANKEY,
  DEFAULT_CLUSTERED_COLUMN,
  DEFAULT_AREA_CHART,
  DEFAULT_COMBO_CHART,
  DEFAULT_FOOTBALL_FIELD,
  DEFAULT_LINE_CHART,
  DEFAULT_STACKED_BAR,
  DEFAULT_STACKED_COLUMN,
  DEFAULT_TORNADO,
  DEFAULT_WATERFALL,
  ChartDeck,
  type AgendaState,
  type ChartSlide,
} from "../core/index.ts";
import type { CheckMark } from "../core/components/index.ts";
import { addLabel } from "../core/deck.ts";

const CHAPTERS: AgendaState["chapters"] = [
  { title: "Market", level: 0 },
  { title: "Historical evolution", level: 1 },
  { title: "Outlook to 2030", level: 1 },
  { title: "Regional structure", level: 1 },
  { title: "Delivery plan", level: 0 },
  { title: "Financials", level: 0 },
  { title: "P&L bridge", level: 1 },
  { title: "Sensitivities", level: 1 },
  { title: "Income flows", level: 1 },
  { title: "Competitive position", level: 0 },
  { title: "Player benchmark", level: 1 },
  { title: "Portfolio priorities", level: 1 },
];

const INITIATIVES: [string, string, number, CheckMark][] = [
  ["Customer data platform", "Single customer view across retail and online", 0.75, "check"],
  ["Dynamic pricing", "Price by region and channel, weekly", 0.25, "cross"],
  ["Store network review", "Close or resize the 40 weakest stores", 0.5, "check"],
  ["Supplier consolidation", "From 120 to 60 suppliers with joint planning", 1, "check"],
  ["Marketplace launch", "Third-party range online, take rate 12%", 0.25, "empty"],
  ["Loyalty relaunch", "Paid tier with free delivery", 0.5, "check"],
];

/** Standalone Harvey balls and checkboxes next to text, outside any table. */
async function initiativesSlide(s: ChartSlide): Promise<void> {
  const head = { size: 10, color: "#000000", bold: true } as const;
  const top = 128;
  const pitch = 52;
  addLabel(
    s.slide,
    "Initiative",
    { left: 48, top: top - 24, width: 300, height: 16 },
    { ...head, align: "Left" },
  );
  addLabel(s.slide, "Progress", { left: 700, top: top - 24, width: 80, height: 16 }, head);
  addLabel(s.slide, "Funded", { left: 812, top: top - 24, width: 80, height: 16 }, head);
  for (const [i, [name, what, fill, mark]] of INITIATIVES.entries()) {
    const y = top + i * pitch;
    const rule = s.slide.shapes.addLine("Straight", { left: 48, top: y - 8, width: 864, height: 0 });
    rule.lineFormat.color = i === 0 ? "#000000" : "#BFBFBF";
    rule.lineFormat.weight = i === 0 ? 0.75 : 0.5;
    addLabel(
      s.slide,
      name,
      { left: 48, top: y, width: 280, height: 20 },
      { size: 12, color: "#000000", bold: true, align: "Left" },
    );
    addLabel(
      s.slide,
      what,
      { left: 48, top: y + 18, width: 600, height: 18 },
      { size: 10, color: "#595959", align: "Left" },
    );
    await s.addSymbol(
      { kind: "harvey", fill },
      { left: 729, top: y + 8, size: 22, id: `initiative-progress-${i}` },
    );
    await s.addSymbol(
      { kind: "check", mark },
      { left: 841, top: y + 9, size: 20, id: `initiative-funded-${i}` },
    );
  }
}

/** One agenda slide per section; `hidden` when the first subchapter's slide follows at once. */
async function agendaSlide(deck: ChartDeck, current: string, id: string, hidden = false) {
  const slide = deck.addSlide({ title: "Agenda" });
  if (hidden) slide.slide.slideShowTransition.hidden = true;
  await slide.addAgenda(
    { chapters: CHAPTERS, current, agendaId: "board-review" },
    { left: 48, top: 96, width: 640, height: 400, id },
  );
}

/** Builds a 15-slide corporate consulting deck using the programmatic `ChartDeck` API. */
export async function buildStarterDeck(): Promise<Uint8Array> {
  const deck = await ChartDeck.create({ palette: "coral", brand: "Reducto | Strategy" });

  await agendaSlide(deck, "Market", "agenda-market");

  // Two-up Stacked Column + Single-Series Column with CAGR & Delta (native c:chart + shapes)
  const s1 = deck.addSlide({
    kicker: "Wealth",
    title: "Asset management stayed flat while Private Banking expanded steadily",
    subtitle: "Underlying market: historical evolution (2019–2024)",
    source: "Source: Market filings; internal analysis",
  });
  await s1.addStackedColumn(
    {
      ...DEFAULT_STACKED_COLUMN,
      unitPrefix: "",
      unitSuffix: "",
      diffArrows: [],
    },
    {
      slot: "left",
      chartTitle: "Asset Managers' AuM by product (€tn)",
      id: "aum-stacked",
      grouped: true,
    },
  );
  await s1.addStackedColumn(
    {
      normalized100: false,
      segmentLabels: "none",
      showTotals: true,
      legendPosition: "none",
      gapWidth: 75,
      unitPrefix: "",
      unitSuffix: "",
      decimals: 1,
      series: [{ name: "Private Banking", color: "#A61C1C" }],
      columns: [
        { label: "2019", values: [0.9] },
        { label: "2020", values: [0.9] },
        { label: "2021", values: [1.0] },
        { label: "2022", values: [1.0] },
        { label: "2023", values: [1.1] },
        { label: "2024", values: [1.3] },
      ],
      cagrArrows: [{ from: "2019", to: "2023", caption: "CAGR" }],
      diffArrows: [{ from: "2023", to: "2024", mode: "percent", caption: "Delta" }],
    },
    {
      slot: "right",
      chartTitle: "Private Banking Clients' Assets (€tn)",
      id: "pb-column",
      grouped: true,
    },
  );

  // Stacked Column with value axis break and category axis breaks
  const sBreak = deck.addSlide({
    kicker: "Wealth",
    title: "Integrated offering market grows to ~€355m by 2030, led by outsourcing",
    subtitle: "Expected market growth · Value axis break keeps the outsourcing split readable",
    source: "Source: Reducto analysis on Assogestioni, AIPB and EFAMA data",
  });
  await sBreak.addStackedColumn(
    {
      normalized100: false,
      segmentLabels: "value",
      showTotals: true,
      legendPosition: "top",
      legendLayout: "row",
      gapWidth: 80,
      unitPrefix: "~",
      unitSuffix: "",
      decimals: 0,
      series: [
        { name: "In-house potential", color: "#B4B4B4" },
        { name: "Outsourcing market", color: "#464646" },
      ],
      columns: [
        { label: "2024", values: [200, 85] },
        { label: "2025F", values: [205, 90] },
        { label: "2026E", values: [215, 90] },
        { label: "2028E", values: [230, 100] },
        { label: "2030E", values: [250, 105] },
      ],
      valueBreak: { from: 25, to: 185 },
      categoryBreaks: ["2028E", "2030E"],
      cagrArrows: [{ from: "2025F", to: "2030E", caption: "CAGR", seriesLabels: true }],
      diffArrows: [],
    },
    { slot: "full", id: "market-break", grouped: true },
  );

  // Ranked bar chart and clustered column chart
  const sRank = deck.addSlide({
    kicker: "Wealth",
    title: "The top two players hold ~45% of assets; Italy outgrows its neighbours",
    subtitle: "Underlying market: competitive arena",
    source: "Source: Assogestioni; company reports; Reducto analysis",
  });
  await sRank.addStackedColumn(DEFAULT_STACKED_BAR, {
    slot: "left",
    chartTitle: "Ranking of leading players by AuM (€bn, 2024)",
    id: "players-bar",
    grouped: true,
  });
  await sRank.addStackedColumn(DEFAULT_CLUSTERED_COLUMN, {
    slot: "right",
    chartTitle: "Wealth management revenues by country (€m)",
    id: "country-clustered",
    grouped: true,
  });

  // Line chart with series labels and a combination chart on a secondary axis
  const sLine = deck.addSlide({
    kicker: "Power Markets",
    title: "Wind capture prices trail baseload; margins rise as offshore scales",
    subtitle: "Day-ahead prices (€/MWh) · Revenue (€m) and EBITDA margin (%)",
    source: "Source: EPEX Spot; company reports; Reducto analysis",
  });
  await sLine.addStackedColumn(DEFAULT_LINE_CHART, {
    slot: "left",
    chartTitle: "Baseload vs. wind capture price (€/MWh)",
    id: "price-line",
    grouped: true,
  });
  await sLine.addStackedColumn(DEFAULT_COMBO_CHART, {
    slot: "right",
    chartTitle: "Revenue by segment (€m) and EBITDA margin",
    id: "revenue-combo",
    grouped: true,
  });

  // Stacked and 100% area: one revenue mix shown as levels and as shares
  const sArea = deck.addSlide({
    kicker: "Channel Mix",
    title: "Online drives all growth since 2019 and is set to overtake retail by 2026",
    subtitle: "Revenue by channel ($bn) · Share of revenue (%)",
    source: "Source: Company reports; Reducto analysis",
  });
  const areaData = {
    ...DEFAULT_AREA_CHART,
    series: DEFAULT_AREA_CHART.series.map(({ name }) => ({ name, color: "" })),
  };
  await sArea.addStackedColumn(
    { ...areaData, cagrArrows: [{ from: "2019", to: "2025E" }] },
    { slot: "left", chartTitle: "Revenue by channel ($bn)", id: "channel-area", grouped: true },
  );
  await sArea.addStackedColumn(
    { ...areaData, layout: "100%", segmentLabels: "percent", valueAxis: false },
    { slot: "right", chartTitle: "Share of revenue (%)", id: "channel-area-100", grouped: true },
  );

  // J-curve: yearly calls and distributions, and the cumulative net cash flow they add up to
  const sJ = deck.addSlide({
    kicker: "Private Equity",
    title: "Fund V bottoms out at –€73m in year 4 and returns its capital by year 8",
    subtitle: "Capital calls, distributions and net cash flow (€m) · Cumulative net cash flow (€m)",
    source: "Source: Fund V LP reporting; Reducto analysis",
  });
  const calls = [-25, -30, -20, -15, -10, -5, -3, 0, 0, 0];
  const dists = [0, 2, 5, 10, 18, 25, 30, 35, 28, 20];
  const years = calls.map((_, i) => "Y" + (i + 1));
  let cum = 0;
  const jCurve = years.map((label, i) => ({ label, values: [(cum += calls[i]! + dists[i]!)] }));
  await sJ.addStackedColumn(
    {
      ...DEFAULT_STACKED_COLUMN,
      series: [
        { name: "Distributions", color: "#A61C1C" },
        { name: "Capital calls", color: "#9CA3AF" },
        { name: "Net cash flow", color: "#1F2937", type: "net", netJoin: "connectors" },
      ],
      columns: years.map((label, i) => ({
        label,
        values: [dists[i]!, calls[i]!, calls[i]! + dists[i]!],
      })),
      segmentLabels: "value",
      showTotals: false,
      gapWidth: 30,
      fontSize: 12,
      legendPosition: "top",
      legendLayout: "row",
      unitPrefix: "€",
      unitSuffix: "m",
      decimals: 0,
      cagrArrows: [],
      diffArrows: [],
      valueLine: null,
    },
    { slot: "left", chartTitle: "Yearly cash flows (€m)", id: "fund-flows", grouped: true },
  );
  await sJ.addStackedColumn(
    {
      ...DEFAULT_LINE_CHART,
      series: [
        { name: "Cumulative net", color: "#A61C1C", type: "line", marker: "circle", labels: "all" },
      ],
      columns: jCurve,
      unitSuffix: "m",
      valueLine: { value: 0, label: "Break-even" },
    },
    {
      slot: "right",
      chartTitle: "Cumulative net cash flow: the J-curve (€m)",
      id: "fund-j-curve",
      grouped: true,
    },
  );

  // Football field valuation summary
  const sFoot = deck.addSlide({
    kicker: "Valuation",
    title: "All methods bracket the current share price; DCF and precedents point higher",
    subtitle: "Implied value per share (€) by method",
    source: "Source: FactSet; Mergermarket; Reducto analysis",
  });
  await sFoot.addStackedColumn(DEFAULT_FOOTBALL_FIELD, {
    slot: "full",
    chartTitle: "Football field: implied value per share (€)",
    id: "valuation-football",
    grouped: true,
  });

  // Marimekko
  const s4 = deck.addSlide({
    kicker: "Market Sizing",
    title: "North America & EMEA represent 70% of the $120B global SaaS market",
    subtitle: "Column width = regional market size ($B) · Segment height = product mix (%)",
    source: "Source: IDC; Gartner; internal market model",
  });
  await s4.addMekko(DEFAULT_MEKKO, { slot: "full", id: "market-mekko" });

  // Pie and doughnut: one sample split two ways
  const sPie = deck.addSlide({
    kicker: "Sample",
    title: "Three in five respondents hold private cover, and most have been diagnosed as severe",
    subtitle: "Survey sample, N = 52 · % of respondents",
    source: "Source: Patient survey, March 2026",
  });
  await sPie.addPie(
    { slices: DEFAULT_PIE.slices, title: "N = 52" },
    { slot: "left", id: "sample-insurance" },
  );
  await sPie.addPie(
    {
      slices: [
        { label: "Severe", value: 48 },
        { label: "Moderate", value: 4 },
      ],
      holePct: 0,
      labelContent: "both",
      categories: "legend",
      pulled: "Moderate",
    },
    { slot: "right", id: "sample-severity" },
  );

  // Universal connectors: a pulled slice broken down in a column on the same slide
  const sMix = deck.addSlide({
    kicker: "Revenue mix",
    title: "Services is a fifth of revenue, and managed services carry most of it",
    subtitle: "FY2025 revenue, € m",
    source: "Source: Management accounts FY2025",
  });
  const mixPie = await sMix.addPie(
    {
      slices: [
        { label: "Services", value: 21 },
        { label: "Other", value: 11 },
        { label: "Hardware", value: 22 },
        { label: "Software", value: 46 },
      ],
      holePct: 0,
      rotation: 52,
      labelContent: "both",
      categories: "outside",
      pulled: "Services",
    },
    { slot: "left", id: "mix-pie" },
  );
  const mixColumn = await sMix.addStackedColumn(
    {
      series: [
        { name: "Managed services", color: "#A61C1C" },
        { name: "Consulting", color: "#E06666" },
        { name: "Training", color: "#D1D5DB" },
      ],
      columns: [{ label: "Services", values: [12, 6, 3] }],
      segmentLabels: "value",
      legendPosition: "series",
      gapWidth: 60,
      unitPrefix: "",
      unitSuffix: "",
      decimals: 0,
      cagrArrows: [],
      diffArrows: [],
    },
    { left: 600, top: 140, width: 260, height: 340, id: "mix-services", grouped: true },
  );
  for (const [slice, corner] of [
    ["Services|from", "Services|Managed services|a"],
    ["Services|to", "Services||a"],
  ] as const)
    await sMix.addConnector(
      { element: mixPie, point: slice },
      { element: mixColumn, point: corner },
      { dash: "dash" },
    );

  await agendaSlide(deck, "Delivery plan", "agenda-delivery");

  // Process flow: phases over a what / how / who table, the pilot step in focus
  const sFlow = deck.addSlide({
    kicker: "Approach",
    title: "A five-step programme moves from diagnosis to a self-sustaining operating model",
    subtitle: "Programme approach · Current focus: Pilot",
    source: "Source: Programme charter; Reducto analysis",
  });
  await sFlow.addProcessFlow(
    {
      ...DEFAULT_PROCESS_FLOW,
      current: "Pilot",
      rows: DEFAULT_PROCESS_FLOW.rows.map((r) =>
        r.title === "Owners"
          ? { ...r, cells: ["Core team with process owners", "", ...r.cells.slice(2)] }
          : r,
      ),
      cells: [
        { row: "Owners", from: "Diagnose", to: "Design", fill: "tint" },
        { row: "Deliverables", from: "Pilot", to: "Pilot", fill: "accent", bold: true },
      ],
    },
    { slot: "full", id: "approach-flow" },
  );

  // Value chain: steps under phases, core processes as boxes, support activities across every step
  await deck
    .addSlide({
      kicker: "Operating model",
      title: "Production and retail carry most of the levers in the value chain",
      subtitle: "Value chain of a consumer goods maker · Where the plan invests",
      source: "Source: Illustrative",
    })
    .addProcessFlow(DEFAULT_VALUE_CHAIN, { slot: "full", id: "value-chain" });

  // Gantt / Project Timeline with Milestones & Harvey Balls
  const s2 = deck.addSlide({
    kicker: "Transformation",
    title: "Core platform build reaches pilot in June ahead of Q3 GA rollout",
    subtitle: "2026 execution roadmap · Owners & Harvey Ball completion status",
    source: "Source: PMO weekly tracker as of Apr 15, 2026",
  });
  await s2.addGantt(DEFAULT_GANTT, { slot: "full", id: "roadmap-gantt" });

  await agendaSlide(deck, "Financials", "agenda-financials");

  // Stacked Waterfall
  const s3 = deck.addSlide({
    kicker: "Profitability",
    title: "Gross margin of 35 after COGS; EBIT lands at 23",
    subtitle: "FY26 P&L bridge by revenue & cost driver",
    source: "Source: FP&A management accounts",
  });
  await s3.addWaterfall(
    { ...DEFAULT_WATERFALL, valueBreak: { from: 4, to: 14, style: "wiggle" } },
    { slot: "full", id: "ebit-waterfall" },
  );

  // Tornado Sensitivity
  const s5 = deck.addSlide({
    kicker: "Sensitivity",
    title: "Enterprise ASP and Net Dollar Retention drive 65% of EBITDA variance",
    subtitle: "One-way EBITDA sensitivity to ±10% movement in key operating levers",
    source: "Source: Valuation model sensitivity run",
  });
  await s5.addTornado(DEFAULT_TORNADO, { slot: "full", id: "ebitda-tornado" });

  // Sankey Flow
  const s7 = deck.addSlide({
    kicker: "Unit Economics",
    title: "FY26 Income Statement Flow from Revenue to Operating Profit",
    subtitle: "Native PowerPoint Bézier ribbons · Click chart to edit flows in the datasheet",
    source: "Source: Consolidated FY26 forecast",
  });
  await s7.addSankey(DEFAULT_SANKEY, { slot: "full", id: "pnl-sankey" });

  await agendaSlide(deck, "Competitive position", "agenda-competition", true);
  await agendaSlide(deck, "Player benchmark", "agenda-benchmark");

  const sTable = deck.addSlide({
    kicker: "Competition",
    title: "Moltiply grows fastest of the players, with a cloud offering but no advisory arm",
    subtitle: "Wealth platform benchmark · Revenue, growth and capabilities",
    source: "Source: Company filings; Reducto analysis",
  });
  await sTable.addTable(
    { ...DEFAULT_TABLE, accentColor: "#A61C1C", fontSize: "fit" },
    { slot: "full", id: "player-table" },
  );

  await deck
    .addSlide({
      kicker: "Market",
      title: "Six trends reshape grocery retail; four of them work against store margins",
      subtitle: "Market trends and their impact on store operations",
      source: "Source: Illustrative",
    })
    .addTable(DEFAULT_TRENDS_TABLE, { slot: "full", id: "trends-table" });

  await deck
    .addSlide({
      kicker: "Competition",
      title: "No player covers every freight service; coverage splits at the warehouse",
      subtitle: "Coverage of freight services by player",
      source: "Source: Illustrative",
    })
    .addTable(DEFAULT_TICK_MATRIX, { slot: "full", id: "tick-matrix" });

  await deck
    .addSlide({
      kicker: "Competition",
      title: "Platforms and new entrants crowd the market; integrators stay few",
      subtitle: "Key players by group",
      source: "Source: Illustrative",
    })
    .addLogoWall(DEFAULT_LOGO_WALL, { slot: "full", id: "logo-wall" });

  await agendaSlide(deck, "Portfolio priorities", "agenda-portfolio");

  // Bubble 2x2 Matrix
  const s6 = deck.addSlide({
    kicker: "Portfolio",
    title: "AI Copilot leads growth while Core ERP anchors cash generation",
    subtitle: "BCG Growth-Share matrix",
    source: "Source: Product P&L & market growth benchmarks",
  });
  await s6.addBubbleMatrix(DEFAULT_BUBBLE_MATRIX, { slot: "full", id: "portfolio-bubble" });

  // Scatter
  const sScatter = deck.addSlide({
    kicker: "Pricing",
    title: "Premium players convert their price position into margin",
    subtitle: "EBIT margin against price index, 2024",
    source: "Source: Company filings; price survey",
  });
  await sScatter.addBubbleMatrix(DEFAULT_SCATTER, { slot: "full", id: "price-scatter" });

  await initiativesSlide(
    deck.addSlide({
      kicker: "Programme",
      title: "Four of six initiatives are funded; pricing and the marketplace lag behind",
      subtitle: "Initiative status · Progress against plan and funding decision",
      source: "Source: PMO tracker; Reducto analysis",
    }),
  );

  return deck.toBytes();
}
