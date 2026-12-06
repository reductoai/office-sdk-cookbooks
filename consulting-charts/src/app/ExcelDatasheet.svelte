<script lang="ts">
  import "@reductoai/xlsx-editor/style.css";
  import { onDestroy, onMount, untrack } from "svelte";
  import { mountXlsxEditor, type XlsxEditorHandle } from "@reductoai/xlsx-editor";
  import type { Workbook } from "@reductoai/xlsx";
  import type { EditEvent, SourceResizeEvent, WorkbookView } from "@reductoai/xlsx/view";
  import { portableFaceProvider, tableFaceProvider } from "@reductoai/xlsx/view";
  import { aptosFaces } from "./aptos.ts";
  import { Button } from "@ui-sdk/svelte/button";
  import { Popover, PopoverContent, PopoverTitle, PopoverTrigger } from "@ui-sdk/svelte/popover";
  import { Tooltip, TooltipContent, TooltipTrigger } from "@ui-sdk/svelte/tooltip";
  import { ArrowLeftRight, CircleAlert, Info, MoveHorizontal, Percent, Upload } from "lucide-svelte";
  import { loadWorkbook } from "../editor/datasheet.ts";
  import {
    colLetter,
    dataShape,
    dataKey,
    detectRange,
    grownRange,
    relayoutGrid,
    type GridLine,
    rangeAddress,
    workbookFromFile,
    autoScale,
    workbookToState,
    type AnyChartState,
    type ChartKind,
    type SeededSheet,
    type SheetRange,
  } from "../sheet/datasheet.ts";
  import { datasheetBus as bus } from "../editor/datasheet-bus.svelte.ts";

  let {
    componentKey,
    kind,
    chartState,
    readFile,
    onSync,
  }: {
    componentKey: string;
    kind: ChartKind;
    chartState: AnyChartState;
    /** The workbook the chart carries in the deck, if any. */
    readFile: () => Uint8Array | undefined;
    /** Commits the chart `key`'s state, with its workbook when the grid changed it. */
    onSync: (key: string, next: AnyChartState, workbook?: Uint8Array) => void;
  } = $props();

  const RANGE_COLOR = "#4472C4";
  const MIN_COLS: Record<ChartKind, number> = {
    "reducto.stackedColumn": 2,
    "reducto.waterfall": 3,
    "reducto.mekko": 2,
    "reducto.gantt": 4,
    "reducto.tornado": 3,
    "reducto.bubble": 4,
    "reducto.sankey": 3,
    "reducto.table": 1,
    "reducto.agenda": 2,
    "reducto.logo-wall": 1,
    "reducto.processFlow": 2,
    "reducto.pie": 2,
  };

  let host = $state<HTMLDivElement | null>(null);
  let fileInput = $state<HTMLInputElement | null>(null);
  let dragging = $state(false);
  let range = $state.raw<SheetRange>({ sheet: 0, r1: 0, c1: 0, r2: 1, c2: 2 });
  let handle: XlsxEditorHandle | null = null;
  let view: WorkbookView | null = null;
  let lastKey = "";
  let lastRange = "";
  let lastData = "";
  /** The chart the open workbook belongs to; it outlives a switch of the props until its last sync. */
  let owner: { key: string; kind: ChartKind; state: AnyChartState } | null = null;
  let dirty = false;
  /** The editor's change count at open or at the last write; -1 while a workbook opens. */
  let savedChanges = -1;
  /** The workbook bytes the deck held when the grid last read or wrote them; an undo puts back others. */
  let carried: Uint8Array | undefined;
  let opening = 0;
  let timer: ReturnType<typeof setTimeout> | null = null;
  let dragDepth = 0;
  let dataTab = "";

  let shape = $derived(dataShape(kind, chartState));

  const workbook = (): Workbook | null => handle?.model.editor?.workbook ?? null;

  /** Inserting, moving or deleting tabs shifts indexes, so the block follows its tab's key. */
  function followTab(wb: Workbook) {
    let at = dataTab ? wb.sheetIndexOfKey(dataTab) : range.sheet;
    if (at < 0) {
      at = 0;
      dataTab = wb.sheetKey(0);
    }
    if (at !== range.sheet) {
      range = { ...range, sheet: at };
      showRange(range);
    }
  }

  /** Edit Data Layout's optional rows, or Transpose Rows and Columns. */
  function relayout(change: { line?: GridLine; transpose?: boolean }) {
    const wb = workbook();
    if (!wb) return;
    dirty = true;
    open(relayoutGrid(wb, range, change), true);
  }

  const GRID_KINDS = new Set<ChartKind>([
    "reducto.stackedColumn",
    "reducto.waterfall",
    "reducto.mekko",
    "reducto.tornado",
    "reducto.pie",
  ]);
  const BASE_KINDS = new Set<ChartKind>(["reducto.stackedColumn", "reducto.waterfall", "reducto.mekko"]);

  function showRange(next: SheetRange) {
    const wb = workbook();
    bus.range = next;
    bus.address = wb ? rangeAddress(wb, next) : "";
    handle?.model.setPinnedSourceMarks([
      {
        sheet: next.sheet,
        r1: next.r1 + 1,
        c1: next.c1 + 1,
        r2: next.r2 + 1,
        c2: next.c2 + 1,
        color: RANGE_COLOR,
        grips: true,
      },
    ]);
  }

  function setRange(next: SheetRange) {
    range = next;
    showRange(next);
    scheduleSync();
  }

  /** Commits the open workbook's chart, and the workbook itself when the grid changed it. */
  /** A file replaced the data: the next sync drops the old data's axis break and range. */
  let replaced = false;

  function syncNow() {
    const wb = workbook();
    if (timer) clearTimeout(timer);
    timer = null;
    const chart = owner;
    if (!wb || !chart) return;
    followTab(wb);
    const result = workbookToState(chart.kind, wb, range, chart.state);
    if (chart.key === componentKey) bus.problems = result.problems;
    const read = result.state ?? chart.state;
    const next = { ...(replaced ? autoScale(read) : read), datasheet: { range } };
    replaced = false;
    const rangeKey = JSON.stringify(next.datasheet);
    const data = dataKey(chart.kind, next);
    if (rangeKey === lastRange && data === lastData && !dirty) return;
    const bytes = dirty ? wb.save() : undefined;
    dirty = false;
    if (bytes) {
      carried = bytes;
      savedChanges = view?.edits?.changes ?? savedChanges;
    }
    chart.state = next;
    if (chart.key === componentKey) {
      lastRange = rangeKey;
      lastData = data;
    }
    onSync(chart.key, next, bytes);
  }

  function sameBytes(a: Uint8Array | undefined, b: Uint8Array | undefined): boolean {
    if (a === b) return true;
    if (!a || !b || a.length !== b.length) return false;
    return a.every((byte, i) => byte === b[i]);
  }

  function scheduleSync() {
    if (timer) clearTimeout(timer);
    timer = setTimeout(syncNow, 120);
  }

  /** The block's corner handles: a drop keeps the header row and the columns the chart needs. */
  function onResize(e: Event) {
    const to = (e as CustomEvent<SourceResizeEvent>).detail;
    if (to.sheet !== range.sheet) return;
    const r1 = to.r1 - 1;
    const c1 = to.c1 - 1;
    setRange({
      sheet: range.sheet,
      r1,
      c1,
      r2: Math.max(r1 + 1, to.r2 - 1),
      c2: Math.max(c1 + MIN_COLS[kind] - 1, to.c2 - 1),
    });
  }

  function onEdit(e: Event) {
    const wb = workbook();
    const block = (e as CustomEvent<EditEvent>).detail;
    if (wb) followTab(wb);
    const next = wb && block ? grownRange(wb, range, block) : null;
    if (next) setRange(next);
  }

  function open(seed: SeededSheet, sync = false) {
    if (!handle) return;
    opening++;
    savedChanges = -1;
    range = seed.range;
    handle.model.open(seed.workbook, {
      initialSheet: seed.range.sheet,
      onView(v) {
        view = v;
        savedChanges = v.edits?.changes ?? 0;
        dataTab = v.edits?.workbook.sheetKey(range.sheet) ?? "";
        showRange(range);
        v.on("edit", onEdit);
        v.on("sourceresize", onResize);
        if (sync) setTimeout(syncNow, 0);
        return () => {
          v.off("edit", onEdit);
          v.off("sourceresize", onResize);
          if (view === v) view = null;
        };
      },
    });
  }

  async function importFile(file: File) {
    try {
      const wb = await workbookFromFile(file);
      dirty = true;
      replaced = true;
      open({ workbook: wb, range: detectRange(wb) }, true);
    } catch (err) {
      bus.problems = [{ text: err instanceof Error ? err.message : String(err) }];
    }
  }

  function reveal(at: { sheet: number; r: number; c: number }) {
    const v = view;
    if (!v) return;
    if (v.getActiveSheetIndex() !== at.sheet) v.setActiveSheet(at.sheet);
    const cell = { r: at.r + 1, c: at.c + 1 };
    v.selectRange({ r1: cell.r, c1: cell.c, r2: cell.r, c2: cell.c }, { activeCell: cell, scroll: true });
    v.canvas.focus();
  }

  function hasFiles(e: DragEvent) {
    return Boolean(e.dataTransfer?.types.includes("Files"));
  }

  onMount(() => {
    bus.importFile = (file) => void importFile(file);
    bus.reveal = reveal;
  });

  /** Opens the chart's workbook from the deck, or a fresh one when its data changed outside the grid. */
  async function load(key: string, state: AnyChartState) {
    const ticket = ++opening;
    const bytes = readFile();
    const seed = await loadWorkbook(kind, state, bytes);
    if (ticket !== opening || key !== lastKey) return;
    carried = bytes;
    owner = { key, kind, state };
    dirty = seed.legacy;
    open(seed, seed.legacy || !state.datasheet);
  }

  $effect(() => {
    if (!host) return;
    const key = componentKey;
    const state = chartState;
    const data = dataKey(kind, state);
    const rangeKey = state.datasheet ? JSON.stringify(state.datasheet) : "";

    if (!handle) {
      handle = mountXlsxEditor(host, {
        proxyUrl: "/reducto",
        fontsUrl: "/fonts",
        fonts: aptosFaces(portableFaceProvider, tableFaceProvider),
        toolbar: false,
        formulaBar: true,
        sheetTabs: true,
        hooks: {
          afterChange: () => {
            const changes = view?.edits?.changes ?? savedChanges;
            if (savedChanges >= 0 && changes !== savedChanges) dirty = true;
            scheduleSync();
          },
        },
      });
    } else if (key === lastKey && data === lastData) {
      if (owner?.key === key) owner.state = state;
      if (timer || dirty || sameBytes(untrack(readFile), carried)) return;
    }
    if (key !== lastKey) {
      if (timer || dirty) untrack(syncNow);
      bus.problems = [];
    }
    owner = null;
    dirty = false;
    lastKey = key;
    lastRange = rangeKey;
    lastData = data;
    untrack(() => void load(key, state));
  });

  onDestroy(() => {
    if (timer || dirty) syncNow();
    if (bus.reveal === reveal) {
      bus.importFile = null;
      bus.reveal = null;
      bus.problems = [];
      bus.range = null;
      bus.address = "";
    }
    handle?.destroy();
    handle = null;
  });
</script>

<div
  class="cc-sheet-pane"
  class:is-dragging={dragging}
  role="region"
  aria-label="Datasheet"
  ondragenter={(e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth++;
    dragging = true;
  }}
  ondragover={(e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    if (e.dataTransfer) e.dataTransfer.dropEffect = "copy";
  }}
  ondragleave={() => {
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) dragging = false;
  }}
  ondrop={(e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    dragDepth = 0;
    dragging = false;
    const file = e.dataTransfer?.files[0];
    if (file) void importFile(file);
  }}
>
  <div class="cc-sheet-head">
    <span class="cc-sheet-lead">
      <Popover openOnHover delay={150}>
        <PopoverTrigger class="cc-shape-info" aria-label="How the chart reads this sheet">
          <Info aria-hidden="true" />
        </PopoverTrigger>
        <PopoverContent class="menu cc-shape-pop" side="bottom" align="start" sideOffset={6}>
          <PopoverTitle class="cc-shape-pop-title">How the chart reads this sheet</PopoverTitle>
          <dl class="cc-shape-roles" aria-label="Columns the chart reads">
            {#each shape.columns as column, i (column)}
              <dt>{colLetter((bus.range?.c1 ?? 0) + i)}</dt>
              <dd>{column}</dd>
            {/each}
          </dl>
          <p>{shape.note}</p>
          <p>
            The chart reads the <span class="cc-shape-pop-block">blue block</span>. Drag its corner to resize it.
            Cells outside it are free for scratch work, and so are other tabs: right-click a tab to insert one.
          </p>
        </PopoverContent>
      </Popover>
      {#if bus.address}
        <span class="cc-range-chip" title="The chart reads this block. Drag its corner to resize it.">
          <span class="cc-range-swatch" aria-hidden="true"></span>{bus.address}
        </span>
      {/if}
    </span>
    <span class="cc-sheet-trail">
      {#if bus.problems.length > 0}
        {@const first = bus.problems.find((p) => p.at)}
        <button
          type="button"
          class="cc-sheet-error"
          aria-live="polite"
          title={bus.problems.map((p) => p.text).join("\n")}
          onclick={() => first?.at && reveal(first.at)}
        >
          <CircleAlert aria-hidden="true" />
          {bus.problems.length === 1 ? "1 problem" : `${bus.problems.length} problems`}
        </button>
      {/if}
      <input
        bind:this={fileInput}
        type="file"
        accept=".xlsx,.csv,.tsv"
        hidden
        onchange={(e) => {
          const file = e.currentTarget.files?.[0];
          if (file) void importFile(file);
          e.currentTarget.value = "";
        }}
      />
      {#if BASE_KINDS.has(kind)}
        {@const on = Boolean((chartState as { baseRow?: boolean }).baseRow)}
        <Tooltip>
          <TooltipTrigger>
            {#snippet render({ props })}
              <Button {...props} class="chip" onclick={() => relayout({ line: "base" })} aria-pressed={on}>
                <Percent aria-hidden="true" />
                <span class="cc-sheet-btn-label">{on ? "Remove 100%=" : "100%="}</span>
              </Button>
            {/snippet}
          </TooltipTrigger>
          <TooltipContent class="cc-tip">{on ? "Remove the 100%= row" : "Add a 100%= row: shares measure against it instead of the category total"}</TooltipContent>
        </Tooltip>
      {/if}
      {#if kind === "reducto.mekko"}
        {@const on = Boolean((chartState as { widthRow?: boolean }).widthRow)}
        <Tooltip>
          <TooltipTrigger>
            {#snippet render({ props })}
              <Button {...props} class="chip" onclick={() => relayout({ line: "width" })} aria-pressed={on}>
                <MoveHorizontal aria-hidden="true" />
                <span class="cc-sheet-btn-label">{on ? "Remove Width" : "Width"}</span>
              </Button>
            {/snippet}
          </TooltipTrigger>
          <TooltipContent class="cc-tip">{on ? "Remove the Width row" : "Add a Width row: each category's width, apart from its total"}</TooltipContent>
        </Tooltip>
      {/if}
      {#if GRID_KINDS.has(kind)}
        <Tooltip>
          <TooltipTrigger>
            {#snippet render({ props })}
              <Button {...props} class="chip" onclick={() => relayout({ transpose: true })}>
                <ArrowLeftRight aria-hidden="true" />
                <span class="cc-sheet-btn-label">Transpose</span>
              </Button>
            {/snippet}
          </TooltipTrigger>
          <TooltipContent class="cc-tip">Transpose rows and columns</TooltipContent>
        </Tooltip>
      {/if}
      <Tooltip>
          <TooltipTrigger>
            {#snippet render({ props })}
              <Button {...props} class="chip" onclick={() => fileInput?.click()}>
                <Upload aria-hidden="true" />
                <span class="cc-sheet-btn-label">Replace from file…</span>
              </Button>
            {/snippet}
          </TooltipTrigger>
          <TooltipContent class="cc-tip">Replace this chart's data with an .xlsx or .csv file. The file becomes the datasheet, and the chart reads its first sheet's table, or the block from A1. Undo puts the old data back.</TooltipContent>
        </Tooltip>
    </span>
  </div>
  <div class="cc-sheet-body">
    <div class="cc-sheet-host" bind:this={host}></div>
  </div>
  {#if dragging}
    <div class="cc-drop" aria-hidden="true">
      <Upload />
      <span>Drop an .xlsx or .csv to replace the data</span>
      <span class="cc-drop-hint">{shape.dropHint ?? `Row 1: ${shape.columns.join(" · ")}`}</span>
    </div>
  {/if}
</div>
