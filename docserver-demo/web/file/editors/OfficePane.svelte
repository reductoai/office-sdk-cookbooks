<script lang="ts">
  import { FilePlus } from "@lucide/svelte";
  import type { OfficeSurface } from "./office-surface.svelte.ts";

  /* The deck or grid in a live file. A read-only pane (a viewer, a stored version) takes no edits. */
  let {
    surface,
    readOnly,
    onBlank,
  }: {
    surface: OfficeSurface;
    readOnly: boolean;
    onBlank?: () => void;
  } = $props();

  $effect(() => surface.setReadOnly(readOnly));

  function adopt(node: HTMLElement) {
    node.append(surface.host);
    return { destroy: () => surface.host.remove() };
  }

  const noun = $derived(surface.kind === "pptx" ? "presentation" : "workbook");
  const GHOST = [62, 0, 0, 88, 94, 71, 0, 90, 83];
  const CELLS = [
    [70, 55, 60, 45],
    [80, 40, 65, 50],
    [60, 70, 0, 55],
    [75, 45, 60, 40],
    [0, 0, 0, 0],
    [65, 50, 70, 60],
  ];
</script>

<div class="office-pane">
  <section class="office-editor" hidden={!surface.hasDoc} use:adopt></section>
  {#if !surface.hasDoc}
    <div class="office-empty">
      {#if onBlank}
        <button type="button" class="chip" onclick={onBlank}>
          <FilePlus aria-hidden="true" />
          Start with a blank {noun}
        </button>
      {:else}
        <div class="loading is-inline is-sweep" role="status" aria-busy="true" aria-label="Waiting for the {noun}">
          <div class="loading-stack">
            <div class="loading-page is-{surface.kind}" aria-hidden="true">
              {#if surface.kind === "xlsx"}
                <div class="ghost-grid">
                  <span class="ghost-cell is-axis"></span>
                  {#each CELLS[0]! as _, col (col)}<span class="ghost-cell is-axis"></span>{/each}
                  {#each CELLS as row, at (at)}
                    <span class="ghost-cell is-axis"></span>
                    {#each row as width, col (col)}
                      <span class="ghost-cell">
                        {#if width}<span class="ghost-line" class:is-head={at === 0} style:width="{width}%"></span>{/if}
                      </span>
                    {/each}
                  {/each}
                </div>
              {:else}
                <div class="ghost">
                  {#each GHOST as width, at (at)}
                    <span class="ghost-line" class:is-head={at === 0} style:width="{width}%"></span>
                  {/each}
                </div>
              {/if}
              <div class="loading-scan"></div>
            </div>
            <div class="loading-detail">Waiting for the {noun}…</div>
          </div>
        </div>
      {/if}
    </div>
  {/if}
  {#if surface.error}
    <div class="office-error">{surface.error}</div>
  {/if}
</div>

<style>
  .office-pane {
    position: relative;
    flex: 1;
    display: flex;
    flex-direction: column;
    min-width: 0;
    min-height: 0;
  }
  .office-editor {
    flex: 1;
    display: flex;
    flex-direction: column;
    min-height: 0;
  }
  .office-editor[hidden] {
    display: none;
  }
  .office-editor > :global(*) {
    flex: 1;
    min-height: 0;
  }
  .office-empty {
    flex: 1;
    display: grid;
    place-items: center;
    position: relative;
    color: var(--rd-ink-3);
    font-size: 13px;
  }
  .loading-page.is-pptx,
  .loading-page.is-xlsx {
    width: 208px;
    height: 117px;
  }
  .ghost-grid {
    position: absolute;
    inset: 0;
    display: grid;
    grid-template-columns: 14px repeat(4, 1fr);
    grid-auto-rows: 1fr;
    gap: 1px;
    background: var(--rd-line);
  }
  .ghost-cell {
    display: flex;
    align-items: center;
    padding: 0 5px;
    background: var(--rd-surface);
  }
  .ghost-cell.is-axis {
    background: var(--rd-hover);
  }
  .ghost-cell .ghost-line {
    height: 3px;
    margin: 0;
  }
  .office-error {
    position: absolute;
    bottom: 10px;
    left: 50%;
    translate: -50% 0;
    padding: 6px 10px;
    border-radius: var(--rd-radius-sm);
    background: var(--rd-red-tint);
    color: var(--rd-red);
    font-size: 12px;
  }
</style>
