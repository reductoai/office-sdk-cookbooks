<script lang="ts">
  import { Button } from "@ui-sdk/svelte/button";
  import { Menu, MenuContent, MenuItem, MenuTrigger } from "@ui-sdk/svelte/menu";
  import type { EditorView, PptxCommand } from "@reductoai/pptx/editor";
  import { insertComponent, type EditorComponent, type PptxEditorModel } from "@reductoai/pptx-editor";
  import {
    BarChart3,
    BarChartHorizontal,
    CalendarRange,
    ChartArea,
    ChartLine,
    CircleAlert,
    Contrast,
    SquareCheck,
    ChevronDown,
    ChevronsRight,
    ChartPie,
    Copy,
    Download,
    FolderOpen,
    GitBranch,
    LayoutGrid,
    ListOrdered,
    Table2,
    Presentation,
    Plus,
    Redo2,
    RotateCcw,
    ScatterChart,
    SlidersHorizontal,
    Trash2,
    Type,
    Undo2,
    Waypoints,
  } from "lucide-svelte";
  import { draftConnector } from "../editor/connector-sync.ts";
  import {
    DEFAULT_AGENDA,
    DEFAULT_PROCESS_FLOW,
    DEFAULT_PIE,
    pieComponent,
    DEFAULT_CHECKBOX,
    DEFAULT_HARVEY_BALL,
    symbolComponent,
    fitProcessFlow,
    DEFAULT_TABLE,
    agendaComponent,
    processFlowComponent,
    tableComponent,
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

  const HMM_PER_PT = 2540 / 72;

  let {
    model,
    view,
    deckName,
    busy,
    onOpenFile,
    onExport,
    onResetDemo,
    error,
  }: {
    model: PptxEditorModel | null;
    view: EditorView | null;
    deckName: string;
    busy: boolean;
    onOpenFile: (file: File) => void;
    onExport: () => void;
    onResetDemo: () => void;
    error: string;
  } = $props();

  let fileInput = $state<HTMLInputElement | null>(null);

  let canUndo = $derived(Boolean(view?.canUndo));
  let canRedo = $derived(Boolean(view?.canRedo));
  let slides = $derived(view?.slides.length ?? 0);
  let ready = $derived(Boolean(view && model && !model.readOnly));
  let disabled = $derived(!ready || busy);

  function run(cmd: PptxCommand) {
    if (!model) return;
    void model.run(cmd);
    requestAnimationFrame(() => model?.ui.focusSlide?.());
  }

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
    agenda: [agendaComponent, DEFAULT_AGENDA],
    processFlow: [processFlowComponent, fitProcessFlow(DEFAULT_PROCESS_FLOW)],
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

<header class="tc-dock">
  <div class="tc-dock-lead">
    <Presentation class="tc-mark" aria-hidden="true" />
    <span class="tc-file-name" title={deckName}>{deckName}</span>
  </div>

  <div class="tc-bar" role="toolbar" aria-label="think-cell">
    <Menu onAction={(value) => void addElement(value)}>
      <MenuTrigger class="tool tool-strong" {disabled}>
        <span class="label">Elements</span>
        <ChevronDown class="caret" />
      </MenuTrigger>
      <MenuContent class="menu">
        <MenuItem class="menu-item" value="stackedColumn">
          <span class="menu-icon"><BarChart3 /></span>
          <span class="menu-text">Stacked Column (CAGR)</span>
        </MenuItem>
        <MenuItem class="menu-item" value="column100">
          <span class="menu-icon"><BarChart3 /></span>
          <span class="menu-text">100% Column</span>
        </MenuItem>
        <MenuItem class="menu-item" value="clusteredColumn">
          <span class="menu-icon"><BarChart3 /></span>
          <span class="menu-text">Clustered Column</span>
        </MenuItem>
        <MenuItem class="menu-item" value="stackedBar">
          <span class="menu-icon"><BarChartHorizontal /></span>
          <span class="menu-text">Stacked Bar (ranked)</span>
        </MenuItem>
        <MenuItem class="menu-item" value="clusteredBar">
          <span class="menu-icon"><BarChartHorizontal /></span>
          <span class="menu-text">Clustered Bar</span>
        </MenuItem>
        <MenuItem class="menu-item" value="line">
          <span class="menu-icon"><ChartLine /></span>
          <span class="menu-text">Line Chart</span>
        </MenuItem>
        <MenuItem class="menu-item" value="area">
          <span class="menu-icon"><ChartArea /></span>
          <span class="menu-text">Area Chart</span>
        </MenuItem>
        <MenuItem class="menu-item" value="area100">
          <span class="menu-icon"><ChartArea /></span>
          <span class="menu-text">100% Area Chart</span>
        </MenuItem>
        <MenuItem class="menu-item" value="combo">
          <span class="menu-icon"><BarChart3 /></span>
          <span class="menu-text">Combination (secondary axis)</span>
        </MenuItem>
        <MenuItem class="menu-item" value="footballField">
          <span class="menu-icon"><BarChartHorizontal /></span>
          <span class="menu-text">Football Field</span>
        </MenuItem>
        <MenuItem class="menu-item" value="pie">
          <span class="menu-icon"><ChartPie /></span>
          <span class="menu-text">Pie / Doughnut</span>
        </MenuItem>
        <MenuItem class="menu-item" value="waterfall">
          <span class="menu-icon"><BarChart3 /></span>
          <span class="menu-text">Stacked Waterfall</span>
        </MenuItem>
        <MenuItem class="menu-item" value="mekko">
          <span class="menu-icon"><LayoutGrid /></span>
          <span class="menu-text">Marimekko</span>
        </MenuItem>
        <MenuItem class="menu-item" value="gantt">
          <span class="menu-icon"><CalendarRange /></span>
          <span class="menu-text">Gantt Timeline</span>
        </MenuItem>
        <MenuItem class="menu-item" value="tornado">
          <span class="menu-icon"><SlidersHorizontal /></span>
          <span class="menu-text">Tornado / Butterfly</span>
        </MenuItem>
        <MenuItem class="menu-item" value="bubble">
          <span class="menu-icon"><ScatterChart /></span>
          <span class="menu-text">Bubble 2×2 Matrix</span>
        </MenuItem>
        <MenuItem class="menu-item" value="sankey">
          <span class="menu-icon"><GitBranch /></span>
          <span class="menu-text">Sankey Flow</span>
        </MenuItem>
        <MenuItem class="menu-item" value="table">
          <span class="menu-icon"><Table2 /></span>
          <span class="menu-text">Table</span>
        </MenuItem>
        <MenuItem class="menu-item" value="processFlow">
          <span class="menu-icon"><ChevronsRight /></span>
          <span class="menu-text">Process Flow</span>
        </MenuItem>
        <MenuItem class="menu-item" value="agenda">
          <span class="menu-icon"><ListOrdered /></span>
          <span class="menu-text">Agenda</span>
        </MenuItem>
        <MenuItem class="menu-item" value="harvey">
          <span class="menu-icon"><Contrast /></span>
          <span class="menu-text">Harvey Ball</span>
        </MenuItem>
        <MenuItem class="menu-item" value="checkbox">
          <span class="menu-icon"><SquareCheck /></span>
          <span class="menu-text">Checkbox</span>
        </MenuItem>
        <MenuItem class="menu-item" value="connector" disabled={!canConnect}>
          <span class="menu-icon"><Waypoints /></span>
          <span class="menu-text">Universal Connector</span>
        </MenuItem>
      </MenuContent>
    </Menu>

    <span class="tc-divider" aria-hidden="true"></span>

    <Button
      class="tool"
      disabled={disabled || !canUndo}
      onclick={() => run({ type: "undo" })}
      title="Undo"
      aria-label="Undo"
    >
      <Undo2 class="glyph" />
    </Button>
    <Button
      class="tool"
      disabled={disabled || !canRedo}
      onclick={() => run({ type: "redo" })}
      title="Redo"
      aria-label="Redo"
    >
      <Redo2 class="glyph" />
    </Button>

    <span class="tc-divider" aria-hidden="true"></span>

    <Button
      class="tool"
      {disabled}
      onclick={() =>
        run({
          type: "addTextBox",
          frame: {
            x: 48 * HMM_PER_PT,
            y: 26 * HMM_PER_PT,
            w: 520 * HMM_PER_PT,
            h: 40 * HMM_PER_PT,
          },
          text: "Slide takeaway headline",
        })}
      title="Add text box"
      aria-label="Add text box"
    >
      <Type class="glyph" />
    </Button>
    <Button
      class="tool"
      {disabled}
      onclick={() => run({ type: "addSlide" })}
      title="New slide"
      aria-label="New slide"
    >
      <Plus class="glyph" />
    </Button>
    <Button
      class="tool"
      {disabled}
      onclick={() => run({ type: "duplicateSlide" })}
      title="Duplicate slide"
      aria-label="Duplicate slide"
    >
      <Copy class="glyph" />
    </Button>
    <Button
      class="tool"
      disabled={disabled || slides < 2}
      onclick={() => run({ type: "deleteSlide" })}
      title="Delete slide"
      aria-label="Delete slide"
    >
      <Trash2 class="glyph" />
    </Button>
  </div>

  <div class="tc-dock-trail">
    {#if error}
      <span class="tc-dock-error" title={error}>
        <CircleAlert aria-hidden="true" />
        <span class="tc-dock-error-text">{error}</span>
      </span>
    {/if}
    <input
      bind:this={fileInput}
      type="file"
      accept=".pptx"
      hidden
      onchange={(e) => {
        const input = e.currentTarget;
        const file = input.files?.[0];
        if (file) onOpenFile(file);
        input.value = "";
      }}
    />
    <Button class="chip" disabled={busy} onclick={() => fileInput?.click()}>
      <FolderOpen />
      <span>Open</span>
    </Button>
    <Button class="chip" disabled={busy} onclick={onResetDemo}>
      <RotateCcw />
      <span>Demo</span>
    </Button>
    <Button class="chip primary" {disabled} onclick={onExport}>
      <Download />
      <span>Export</span>
    </Button>
  </div>
</header>
