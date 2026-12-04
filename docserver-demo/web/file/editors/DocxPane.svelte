<script lang="ts">
  import { onDestroy, onMount, untrack } from "svelte";
  import type { EditorModel } from "@reductoai/docx-editor";
  import { FilePlus } from "@lucide/svelte";
  import { AgentCursor } from "./edit-cursor.ts";
  import { editRegions } from "./edit-regions.ts";
  import { loadPrefs, savePrefs } from "../../lib/prefs.ts";

  /* The published Word editor, adopted from where it was mounted, without its own toolbar. */
  let {
    model,
    host,
    onBlank,
    follow = $bindable(loadPrefs().followEdits),
  }: {
    model: EditorModel;
    host: HTMLElement;
    onBlank?: () => void;
    follow?: boolean;
  } = $props();

  let cursor: AgentCursor | null = null;
  let mountEl: HTMLElement;

  const hasDoc = $derived(model.ir !== null);

  /** The agent changed these body blocks; null when the edit is unattributable. */
  export function pointEdits(dirtyBlocks: number[] | null): void {
    const ir = model.ir;
    if (!ir || !cursor) return;
    cursor.remount();
    const regions = dirtyBlocks ? editRegions(ir, dirtyBlocks) : [];
    if (regions.length) cursor.point(regions);
    else cursor.unpin();
  }

  export function turnStarted(): void {
    cursor?.turnStarted();
  }

  export function turnEnded(): void {
    cursor?.turnEnded();
  }

  let followSeen = untrack(() => follow);
  $effect(() => {
    const on = follow;
    if (on === followSeen) return;
    followSeen = on;
    savePrefs({ followEdits: on });
    if (!cursor) return;
    cursor.follow = on;
    if (on) cursor.resumeFollow();
  });

  onMount(() => {
    mountEl.append(host);
    if (model.pagesEl) {
      cursor = new AgentCursor(model.pagesEl);
      cursor.follow = follow;
    }
  });

  onDestroy(() => {
    cursor?.destroy();
    cursor = null;
    host.remove();
  });
</script>

<div class="agent-editor" class:is-locked={model.locked} class:is-readonly={model.readOnly} aria-busy={model.locked}>
  <div class="docx-mount" bind:this={mountEl}></div>
  {#if !hasDoc && onBlank}
    <div class="docx-empty">
      <button type="button" class="chip" onclick={onBlank}>
        <FilePlus aria-hidden="true" />
        Start with a blank document
      </button>
    </div>
  {/if}
</div>

<style>
  .agent-editor {
    position: relative;
    flex: 1;
    display: flex;
    flex-direction: column;
    min-width: 0;
    min-height: 0;
  }
  .docx-mount {
    flex: 1;
    min-height: 0;
    display: flex;
  }
  .docx-mount > :global(.docx-host) {
    flex: 1;
    min-width: 0;
    display: flex;
  }
  .docx-mount :global(.docx-host > .editor) {
    flex: 1;
    min-width: 0;
    height: auto;
  }
  .docx-empty {
    position: absolute;
    inset: 0;
    display: grid;
    place-items: center;
    pointer-events: none;
  }
  .docx-empty > :global(*) {
    pointer-events: auto;
  }
</style>
