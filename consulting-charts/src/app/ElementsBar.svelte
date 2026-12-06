<script lang="ts">
  import { Button } from "@ui-sdk/svelte/button";
  import type { EditorView, PptxCommand } from "@reductoai/pptx/editor";
  import type { PptxEditorModel } from "@reductoai/pptx-editor";
  import {
    CircleAlert,
    Copy,
    Download,
    FolderOpen,
    Plus,
    Presentation,
    Redo2,
    RotateCcw,
    Trash2,
    Type,
    Undo2,
  } from "lucide-svelte";
  import InsertMenu from "./InsertMenu.svelte";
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

</script>

<header class="cc-dock">
  <div class="cc-dock-lead">
    <Presentation class="cc-mark" aria-hidden="true" />
    <span class="cc-file-name" title={deckName}>{deckName}</span>
    <span class="cc-divider" aria-hidden="true"></span>
  </div>

  <div class="cc-bar" role="toolbar" aria-label="Slide tools">
    <InsertMenu {model} {view} {disabled} />

    <span class="cc-divider" aria-hidden="true"></span>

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

    <span class="cc-divider" aria-hidden="true"></span>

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

  <div class="cc-dock-trail">
    {#if error}
      <span class="cc-dock-error" title={error}>
        <CircleAlert aria-hidden="true" />
        <span class="cc-dock-error-text">{error}</span>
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
