<script lang="ts">
  import "@reductoai/pptx-editor/style.css";
  import { onDestroy, onMount } from "svelte";
  import { Resizable, ResizableHandle, ResizablePanel } from "@ui-sdk/svelte/resizable";
  import { blankPresentationBytes } from "@reductoai/pptx/blank";
  import { officeFaces } from "./fonts.ts";
  import type { ComponentInfo, EditorView } from "@reductoai/pptx/editor";
  import {
    mountComponents,
    mountPptxEditor,
    watch,
    type ComponentViews,
    type PptxEditorHandle,
    type PptxEditorModel,
  } from "@reductoai/pptx-editor";
  import AnnotationsPane from "./AnnotationsPane.svelte";
  import { applyAgendaEdit, createChapterSlides } from "../editor/agenda-sync.ts";
  import { followConnectors } from "../editor/connector-sync.ts";
  import type { AgendaState } from "../core/components/index.ts";
  import { THINK_CELL_COMPONENTS } from "../editor/components.ts";
  import { DATASHEET_FILE, type AnyChartState, type ChartKind } from "../editor/datasheet.ts";
  import ExcelDatasheet from "./ExcelDatasheet.svelte";
  import { pruneWorkbooks } from "../editor/datasheet-store.ts";
  import { buildStarterDeck } from "./starter-deck.ts";
  import ThinkCellBar from "./ThinkCellBar.svelte";

  let stageHost = $state<HTMLDivElement | null>(null);
  let handle: PptxEditorHandle | null = null;
  let stopWatch: (() => void) | null = null;
  let model = $state<PptxEditorModel | null>(null);
  let view = $state.raw<EditorView | null>(null);
  let modelError = $state("");
  let views = $state<ComponentViews | null>(null);

  let deckName = $state("Q4-Board-Review.pptx");
  let error = $state("");
  let busy = $state(true);
  let pinnedKey = $state<string | null>(null);

  let onSlide = $derived.by<ComponentInfo[]>(() => {
    const v = view;
    if (!v) return [];
    return v.components.filter((c) => c.slide === v.slide);
  });

  let selected = $derived.by<ComponentInfo | null>(() => {
    if (!view) return null;
    const selKey =
      view.selection.kind === "objects" && view.selection.keys.length === 1
        ? view.selection.keys[0]
        : view.selection.kind === "text"
          ? view.selection.key
          : undefined;
    if (selKey) {
      const hit = onSlide.find((c) => selKey === c.shapeKey || selKey.startsWith(`${c.shapeKey}.`));
      if (hit) return hit;
    }
    if (pinnedKey) {
      const hit = onSlide.find((c) => c.key === pinnedKey);
      if (hit) return hit;
    }
    return onSlide[0] ?? null;
  });

  function isChartKind(type: string): type is ChartKind {
    return (
      type === "reducto.stackedColumn" ||
      type === "reducto.waterfall" ||
      type === "reducto.mekko" ||
      type === "reducto.gantt" ||
      type === "reducto.tornado" ||
      type === "reducto.bubble" ||
      type === "reducto.sankey" ||
      type === "reducto.table" ||
      type === "reducto.agenda" ||
      type === "reducto.processFlow" ||
      type === "reducto.pie"
    );
  }

  async function loadStarter(target: PptxEditorModel | null = model) {
    if (!target) return;
    busy = true;
    error = "";
    try {
      const bytes = await buildStarterDeck();
      deckName = "Q4-Board-Review.pptx";
      await target.open(bytes, deckName);
      await target.laidOut();
    } catch (err) {
      error = err instanceof Error ? err.message : String(err);
    } finally {
      busy = false;
    }
  }

  async function handleOpenFile(file: File) {
    if (!model) return;
    busy = true;
    error = "";
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      deckName = file.name;
      await model.open(bytes, file.name);
      await model.laidOut();
    } catch (err) {
      error = err instanceof Error ? err.message : String(err);
    } finally {
      busy = false;
    }
  }

  async function handleExport() {
    if (!model) return;
    const bytes = await model.save();
    const blob = new Blob([bytes as BlobPart], {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = deckName.endsWith(".pptx") ? deckName : `${deckName}.pptx`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  let agendaQueue: Promise<unknown> = Promise.resolve();

  /** Agenda edits touch many slides, so they run one after another. */
  function queueAgenda(job: () => Promise<unknown>) {
    agendaQueue = agendaQueue.then(job).catch((err) => {
      error = err instanceof Error ? err.message : String(err);
    });
  }

  function handleCommit(key: string, next: unknown, workbook?: Uint8Array) {
    if (!views || !model) return;
    const source = view?.components.find((c) => c.key === key);
    const files = workbook ? { [DATASHEET_FILE]: workbook } : undefined;
    if (source?.type !== "reducto.agenda" || !sharedListChanged(source, next as AgendaState)) {
      void views.commit(key, next, files ? { files } : {});
      return;
    }
    const deck = { model, views };
    queueAgenda(() => applyAgendaEdit(deck, source, next as AgendaState, files));
  }

  function sharedListChanged(source: ComponentInfo, next: AgendaState) {
    const prev = source.state as AgendaState;
    return JSON.stringify(prev.chapters) !== JSON.stringify(next.chapters) || prev.datasheet !== next.datasheet;
  }

  function handleChapterSlides(source: ComponentInfo, levels: number) {
    if (!views || !model) return;
    const deck = { model, views };
    queueAgenda(() => createChapterSlides(deck, source, levels));
  }

  onMount(() => {
    void pruneWorkbooks().catch(() => {});
    if (!stageHost) return;
    handle = mountPptxEditor(stageHost, {
      proxyUrl: "/reducto",
      fontsUrl: "/fonts",
      fonts: officeFaces(),
      toolbar: false,
      statusBar: false,
      deck: blankPresentationBytes(),
      name: deckName,
      components: THINK_CELL_COMPONENTS,
    });
    model = handle.model;
    view = handle.model.view;
    modelError = handle.model.error || handle.model.licenseError || "";
    views = mountComponents(handle.model, THINK_CELL_COMPONENTS);
    const syncConnectors = followConnectors(handle.model, views);
    stopWatch = watch(
      () => ({
        view: handle!.model.view,
        error: handle!.model.error,
        licenseError: handle!.model.licenseError,
      }),
      (snap) => {
        if (snap.view !== view) void syncConnectors();
        view = snap.view;
        modelError = snap.error || snap.licenseError || "";
      },
    );
    void handle.model.laidOut().then(() => loadStarter(handle?.model ?? null));
  });

  onDestroy(() => {
    stopWatch?.();
    stopWatch = null;
    handle?.destroy();
    handle = null;
  });
</script>

<div class="tc-app">
  <ThinkCellBar
    {model}
    {view}
    {deckName}
    {busy}
    onOpenFile={(file) => void handleOpenFile(file)}
    onExport={() => void handleExport()}
    onResetDemo={() => void loadStarter()}
    error={error || modelError}
  />

  {#snippet datasheet()}
    {#if selected && isChartKind(selected.type)}
      <ExcelDatasheet
        componentKey={selected.key}
        kind={selected.type}
        chartState={selected.state as AnyChartState}
        readFile={() => views?.file(selected.key, DATASHEET_FILE)}
        onSync={(key, next, workbook) => handleCommit(key, next, workbook)}
      />
    {/if}
  {/snippet}

  <div class="tc-main">
    <Resizable class="tc-split-h">
      <ResizablePanel defaultSize={62} minSize={40} class="tc-pane">
        <div class="tc-stage-wrap">
          <div class="tc-editor-fill" bind:this={stageHost}></div>
        </div>
      </ResizablePanel>

      <ResizableHandle class="tc-handle-v" aria-label="Resize inspector" />

      <ResizablePanel defaultSize={38} minSize={24} maxSize={60} class="tc-pane">
        <AnnotationsPane
          {selected}
          {onSlide}
          onPick={(c) => {
            pinnedKey = c.key;
            views?.select(c);
          }}
          onCommit={handleCommit}
          onChapterSlides={handleChapterSlides}
          datasheet={selected && isChartKind(selected.type) ? datasheet : undefined}
        />
      </ResizablePanel>
    </Resizable>
  </div>
</div>
