<script lang="ts">
  import { Menu, MenuContent, MenuGroup, MenuGroupLabel, MenuItem, MenuTrigger } from "@ui-sdk/svelte/menu";
  import type { EditorView } from "@reductoai/pptx/editor";
  import { insertComponent, type EditorComponent, type PptxEditorModel } from "@reductoai/pptx-editor";
  import {
    BarChart3,
    BarChartHorizontal,
    Building2,
    CalendarRange,
    ChartArea,
    ChartLine,
    ChartPie,
    ChevronDown,
    ChevronsRight,
    Contrast,
    GitBranch,
    LayoutGrid,
    ListChecks,
    ListOrdered,
    Plus,
    ScatterChart,
    SlidersHorizontal,
    SquareCheck,
    Table2,
    TrendingUp,
    Waypoints,
    Workflow,
  } from "lucide-svelte";
  import { draftConnector } from "../editor/connector-sync.ts";
  import {
    DEFAULT_AGENDA,
    DEFAULT_PROCESS_FLOW,
    DEFAULT_VALUE_CHAIN,
    DEFAULT_PIE,
    pieComponent,
    DEFAULT_CHECKBOX,
    DEFAULT_HARVEY_BALL,
    symbolComponent,
    fitProcessFlow,
    DEFAULT_TABLE,
    DEFAULT_TICK_MATRIX,
    DEFAULT_TRENDS_TABLE,
    agendaComponent,
    processFlowComponent,
    tableComponent,
    DEFAULT_LOGO_WALL,
    logoWallComponent,
    DEFAULT_BUBBLE_MATRIX,
    DEFAULT_GANTT,
    DEFAULT_MEKKO,
    DEFAULT_SANKEY,
    DEFAULT_CLUSTERED_COLUMN,
    DEFAULT_AREA_100_CHART,
    DEFAULT_AREA_CHART,
    DEFAULT_COMBO_CHART,
    DEFAULT_FOOTBALL_FIELD,
    DEFAULT_LINE_CHART,
    DEFAULT_STACKED_BAR,
    DEFAULT_STACKED_COLUMN,
    DEFAULT_TORNADO,
    DEFAULT_WATERFALL,
    bubbleMatrixComponent,
    ganttComponent,
    mekkoComponent,
    sankeyComponent,
    stackedColumnComponent,
    tornadoComponent,
    waterfallComponent,
    connectorComponent,
  } from "../core/components/index.ts";


  /** The Insert menu: every element, grouped, added to the current slide. */
  let {
    model,
    view,
    disabled = false,
    triggerClass = "tool tool-strong",
  }: { model: PptxEditorModel | null; view: EditorView | null; disabled?: boolean; triggerClass?: string } = $props();

  type Entry = { value: string; label: string; icon: typeof BarChart3 };
  const GROUPS: { title: string; items: Entry[] }[] = [
    {
      title: "Columns and bars",
      items: [
        { value: "stackedColumn", label: "Stacked column", icon: BarChart3 },
        { value: "column100", label: "100% column", icon: BarChart3 },
        { value: "clusteredColumn", label: "Clustered column", icon: BarChart3 },
        { value: "stackedBar", label: "Stacked bar", icon: BarChartHorizontal },
        { value: "clusteredBar", label: "Clustered bar", icon: BarChartHorizontal },
        { value: "combo", label: "Combination", icon: BarChart3 },
        { value: "waterfall", label: "Waterfall", icon: BarChart3 },
      ],
    },
    {
      title: "Lines and areas",
      items: [
        { value: "line", label: "Line", icon: ChartLine },
        { value: "area", label: "Area", icon: ChartArea },
        { value: "area100", label: "100% area", icon: ChartArea },
      ],
    },
    {
      title: "Parts of a whole",
      items: [
        { value: "pie", label: "Pie", icon: ChartPie },
        { value: "mekko", label: "Marimekko", icon: LayoutGrid },
        { value: "sankey", label: "Sankey", icon: GitBranch },
      ],
    },
    {
      title: "Comparison",
      items: [
        { value: "bubble", label: "Bubble", icon: ScatterChart },
        { value: "tornado", label: "Tornado", icon: SlidersHorizontal },
        { value: "footballField", label: "Football field", icon: BarChartHorizontal },
      ],
    },
    {
      title: "Plans",
      items: [
        { value: "gantt", label: "Gantt", icon: CalendarRange },
        { value: "processFlow", label: "Process flow", icon: ChevronsRight },
        { value: "valueChain", label: "Value chain", icon: Workflow },
        { value: "agenda", label: "Agenda", icon: ListOrdered },
      ],
    },
    {
      title: "Table and symbols",
      items: [
        { value: "table", label: "Table", icon: Table2 },
        { value: "logoWall", label: "Logo wall", icon: Building2 },
        { value: "trendsTable", label: "Trends table", icon: TrendingUp },
        { value: "tickMatrix", label: "Tick matrix", icon: ListChecks },
        { value: "harvey", label: "Harvey ball", icon: Contrast },
        { value: "checkbox", label: "Checkbox", icon: SquareCheck },
        { value: "connector", label: "Connector", icon: Waypoints },
      ],
    },
  ];

  const ELEMENTS: Record<string, [EditorComponent<any>, object]> = {
    stackedColumn: [stackedColumnComponent, DEFAULT_STACKED_COLUMN],
    column100: [
      stackedColumnComponent,
      { ...DEFAULT_STACKED_COLUMN, layout: "100%", showTotals: false, cagrArrows: [], diffArrows: [] },
    ],
    clusteredColumn: [stackedColumnComponent, DEFAULT_CLUSTERED_COLUMN],
    stackedBar: [stackedColumnComponent, DEFAULT_STACKED_BAR],
    clusteredBar: [
      stackedColumnComponent,
      { ...DEFAULT_CLUSTERED_COLUMN, orientation: "bar", gapWidth: 40, cagrArrows: [] },
    ],
    line: [stackedColumnComponent, DEFAULT_LINE_CHART],
    combo: [stackedColumnComponent, DEFAULT_COMBO_CHART],
    area: [stackedColumnComponent, DEFAULT_AREA_CHART],
    area100: [stackedColumnComponent, DEFAULT_AREA_100_CHART],
    footballField: [stackedColumnComponent, DEFAULT_FOOTBALL_FIELD],
    waterfall: [waterfallComponent, DEFAULT_WATERFALL],
    mekko: [mekkoComponent, DEFAULT_MEKKO],
    gantt: [ganttComponent, DEFAULT_GANTT],
    tornado: [tornadoComponent, DEFAULT_TORNADO],
    bubble: [bubbleMatrixComponent, DEFAULT_BUBBLE_MATRIX],
    sankey: [sankeyComponent, DEFAULT_SANKEY],
    table: [tableComponent, DEFAULT_TABLE],
    trendsTable: [tableComponent, DEFAULT_TRENDS_TABLE],
    tickMatrix: [tableComponent, DEFAULT_TICK_MATRIX],
    logoWall: [logoWallComponent, DEFAULT_LOGO_WALL],
    agenda: [agendaComponent, DEFAULT_AGENDA],
    processFlow: [processFlowComponent, fitProcessFlow(DEFAULT_PROCESS_FLOW)],
    valueChain: [processFlowComponent, fitProcessFlow(DEFAULT_VALUE_CHAIN)],
    pie: [pieComponent, DEFAULT_PIE],
    harvey: [symbolComponent, DEFAULT_HARVEY_BALL],
    checkbox: [symbolComponent, DEFAULT_CHECKBOX],
  };

  let canConnect = $derived(
    (view?.components.filter((c) => c.slide === view?.slide && c.type !== "reducto.connector").length ?? 0) >= 2,
  );

  async function addConnector() {
    const draft = view && draftConnector(view);
    if (!model || !draft) return;
    await insertComponent(model, connectorComponent, draft.state, { left: draft.left, top: draft.top });
  }

  async function addElement(kind: string) {
    if (kind === "connector") return addConnector();
    const entry = ELEMENTS[kind];
    if (!model || !entry) return;
    await insertComponent(model, entry[0], structuredClone(entry[1]), { left: 48, top: 96 });
  }
</script>

<Menu onAction={(value) => void addElement(value)}>
  <MenuTrigger class={triggerClass} {disabled}>
    <Plus class="glyph" aria-hidden="true" />
    <span class="label">Insert</span>
    <ChevronDown class="caret" aria-hidden="true" />
  </MenuTrigger>
  <MenuContent class="menu cc-insert-menu">
    {#each GROUPS as group (group.title)}
      <MenuGroup class="menu-group">
        <MenuGroupLabel class="menu-group-label">{group.title}</MenuGroupLabel>
        {#each group.items as item (item.value)}
          <MenuItem class="menu-item" value={item.value} disabled={item.value === "connector" && !canConnect}>
            <span class="menu-icon"><item.icon /></span>
            <span class="menu-text">{item.label}</span>
          </MenuItem>
        {/each}
      </MenuGroup>
    {/each}
  </MenuContent>
</Menu>
