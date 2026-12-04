<script lang="ts">
  import { onMount } from "svelte";
  import { Switch, SwitchThumb } from "@ui-sdk/svelte/switch";
  import type { LiveVersion } from "../../../shared/protocol.ts";
  import { formatAge } from "../../lib/format.ts";

  let {
    versions,
    live,
    previewing,
    comparing,
    since,
    restoring,
    highlight = $bindable(),
    onPreview,
    onChangesSince,
    onRestore,
    onExit,
  }: {
    versions: readonly LiveVersion[];
    live: number;
    previewing: number | null;
    /** The version the shown changes are measured from. */
    comparing: number | null;
    /** The version this tab showed on the last visit, when others wrote after it. */
    since: number | null;
    restoring: boolean;
    /** Show a previewed version as tracked changes against the one before it. */
    highlight: boolean;
    onPreview: (version: number) => void;
    onChangesSince: () => void;
    onRestore: () => void;
    onExit: () => void;
  } = $props();

  let now = $state(Date.now());
  onMount(() => {
    const timer = setInterval(() => (now = Date.now()), 30_000);
    return () => clearInterval(timer);
  });

  const shown = $derived(previewing ?? live);
  const sinceShown = $derived(since !== null && previewing === live && comparing === since);

  function span(entry: LiveVersion): string {
    const last = new Date(entry.at).toLocaleString();
    return entry.since ? `${new Date(entry.since).toLocaleString()} – ${last}` : last;
  }
</script>

<div class="history">
  {#if versions.length > 1}
    <label class="history-option">
      <Switch class="switch" checked={highlight} onCheckedChange={(on) => (highlight = on)}>
        <SwitchThumb class="switch-thumb" />
      </Switch>
      Highlight changes
    </label>
  {/if}
  {#if since !== null}
    <button
      type="button"
      class="history-since"
      class:is-active={sinceShown}
      disabled={restoring}
      onclick={onChangesSince}>Changes since your last visit</button
    >
  {/if}
  {#if versions.length === 0}
    <p class="empty-hint">
      No versions yet. Each upload, restore and burst of edits by one writer adds one here.
    </p>
  {:else}
    <ol class="history-list" aria-label="Document versions">
      {#each versions.toReversed() as entry, back (entry.version)}
        {@const label = `v${versions.length - back}`}
        {@const current = entry.version === shown}
        <li class="history-row" class:is-current={current} class:is-preview={current && previewing !== null}>
          <button
            type="button"
            class="history-pick"
            aria-current={current ? "true" : undefined}
            disabled={restoring}
            onclick={() => onPreview(entry.version)}
          >
            <span class="history-version">{label}</span>
            <span class="history-meta">
              <span class="history-author">{entry.author}</span>
              {#if entry.edits > 1}<span class="history-edits">{entry.edits} edits</span>{/if}
              <span class="history-age" title={span(entry)}>{formatAge(now - entry.at)}</span>
            </span>
            {#if entry.version === live}
              <span class="history-tag is-live">live</span>
            {:else if current}
              <span class="history-tag is-preview">viewing</span>
            {/if}
          </button>
          {#if current && previewing !== null}
            <div class="history-actions">
              {#if entry.version !== live}
                <button type="button" class="btn btn-primary" disabled={restoring} onclick={onRestore}
                  >{restoring ? "Restoring…" : `Restore ${label}`}</button
                >
              {/if}
              <button type="button" class="btn" disabled={restoring} onclick={onExit}>Back to live</button>
            </div>
          {/if}
        </li>
      {/each}
    </ol>
  {/if}
</div>

<style>
  .history {
    min-height: 0;
    overflow: auto;
    padding: 8px;
  }
  .history-option {
    display: flex;
    align-items: center;
    gap: 8px;
    padding: 4px 8px 10px;
    color: var(--rd-ink-2);
    font-size: 12px;
    cursor: pointer;
  }
  .history-option :global(.switch) {
    display: inline-flex;
    flex: none;
    align-items: center;
    width: 26px;
    height: 15px;
    padding: 2px;
    border: 0;
    border-radius: 999px;
    background: var(--rd-line, #d0d0d0);
    cursor: pointer;
    transition: background 120ms;
  }
  .history-option :global(.switch[data-checked]) {
    background: var(--rd-accent);
  }
  .history-option :global(.switch:focus-visible) {
    outline: 2px solid var(--rd-accent);
    outline-offset: 2px;
  }
  .history-option :global(.switch-thumb) {
    display: block;
    width: 11px;
    height: 11px;
    border-radius: 50%;
    background: #fff;
    transition: transform 120ms;
  }
  .history-option :global(.switch-thumb[data-checked]) {
    transform: translateX(11px);
  }
  .empty-hint {
    margin: 2.5rem 4px 0;
    color: var(--rd-ink-3);
    font-size: 12.5px;
    text-align: center;
  }
  .history-list {
    display: grid;
    gap: 2px;
    margin: 0;
    padding: 0;
    list-style: none;
  }
  .history-row {
    border-radius: var(--rd-radius-sm);
  }
  .history-row.is-current {
    background: var(--rd-hover);
  }
  .history-row.is-preview {
    background: color-mix(in srgb, var(--warn, #e8a33d) 12%, transparent);
  }
  .history-pick {
    display: flex;
    align-items: center;
    gap: 10px;
    width: 100%;
    padding: 7px 8px;
    border: 0;
    border-radius: var(--rd-radius-sm);
    background: transparent;
    color: var(--rd-ink-2);
    font-size: 12px;
    text-align: left;
    cursor: pointer;
  }
  .history-pick:hover:not(:disabled) {
    background: var(--rd-hover-2);
  }
  .history-pick:focus-visible {
    outline: 2px solid var(--rd-accent);
    outline-offset: -2px;
  }
  .history-version {
    flex: none;
    min-width: 2.4rem;
    color: var(--rd-ink);
    font-weight: 500;
    font-variant-numeric: tabular-nums;
  }
  .history-meta {
    display: flex;
    flex: 1;
    gap: 6px;
    min-width: 0;
  }
  .history-author {
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .history-edits {
    flex: none;
    color: var(--rd-ink-3);
    font-size: 11.5px;
  }
  .history-since {
    display: flex;
    align-items: center;
    width: 100%;
    margin: 0 0 8px;
    padding: 7px 8px;
    border: 1px solid var(--rd-line, #d0d0d0);
    border-radius: var(--rd-radius-sm);
    background: transparent;
    color: var(--rd-ink);
    font-size: 12px;
    cursor: pointer;
  }
  .history-since:hover:not(:disabled),
  .history-since.is-active {
    background: var(--rd-hover);
  }
  .history-since:focus-visible {
    outline: 2px solid var(--rd-accent);
    outline-offset: -2px;
  }
  .history-age {
    flex: none;
    margin-left: auto;
    color: var(--rd-ink-3);
    font-size: 11.5px;
  }
  .history-tag {
    flex: none;
    padding: 1px 6px;
    border-radius: 999px;
    font-size: 10.5px;
    font-weight: 500;
  }
  .history-tag.is-live {
    background: color-mix(in srgb, var(--ok, #2f9e44) 14%, transparent);
    color: var(--ok, #2f9e44);
  }
  .history-tag.is-preview {
    background: color-mix(in srgb, var(--warn, #e8a33d) 22%, transparent);
    color: var(--rd-ink);
  }
  .history-actions {
    display: flex;
    gap: 6px;
    padding: 0 8px 8px;
  }
</style>
