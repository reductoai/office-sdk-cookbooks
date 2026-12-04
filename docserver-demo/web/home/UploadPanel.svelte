<script lang="ts">
  import { ChevronDown, CircleAlert, CircleCheck, RotateCw, X } from "@lucide/svelte";
  import { KIND_ICON } from "../lib/kinds.ts";
  import type { FileView } from "../../shared/protocol.ts";
  import type { Upload, UploadQueue } from "./uploads.svelte.ts";

  const { queue, onOpen }: { queue: UploadQueue; onOpen: (file: FileView) => void } = $props();
  let collapsed = $state(false);

  const plural = (count: number, word: string) => `${count} ${word}${count === 1 ? "" : "s"}`;

  const title = $derived.by(() => {
    if (queue.active > 0) return `Uploading ${plural(queue.active, "file")}`;
    if (queue.failed > 0 && queue.done === 0) return `${plural(queue.failed, "upload")} failed`;
    if (queue.failed > 0) return `${plural(queue.done, "upload")} complete, ${queue.failed} failed`;
    return `${plural(queue.done, "upload")} complete`;
  });

  const percent = (item: Upload) => `${Math.round(item.sent * 100)}%`;
</script>

{#if queue.items.length > 0}
  <section class="uploads" aria-label="Uploads">
    <header>
      <strong role="status">{title}</strong>
      <button type="button" class="icon" class:is-flipped={collapsed} aria-label={collapsed ? "Expand" : "Collapse"} aria-expanded={!collapsed} onclick={() => (collapsed = !collapsed)}>
        <ChevronDown aria-hidden="true" />
      </button>
      {#if queue.active === 0}
        <button type="button" class="icon" aria-label="Close" onclick={() => queue.clear()}><X aria-hidden="true" /></button>
      {/if}
    </header>
    {#if queue.active > 0}
      <div class="bar" role="progressbar" aria-label="Total progress" aria-valuemin={0} aria-valuemax={100} aria-valuenow={Math.round(queue.progress * 100)}>
        <span style="width: {queue.progress * 100}%"></span>
      </div>
    {/if}
    {#if !collapsed}
      <ul>
        {#each queue.items as item (item.key)}
          {@const Icon = KIND_ICON[item.kind]}
          <li class="kind-{item.kind}" class:is-failed={item.state === "failed"}>
            <Icon aria-hidden="true" />
            <span class="name">
              {#if item.state === "done" && item.file}
                {@const file = item.file}
                <a href="/d/{file.id}" onclick={(event) => { if (event.button || event.metaKey || event.ctrlKey || event.shiftKey) return; event.preventDefault(); onOpen(file); }}>{item.name}</a>
              {:else}
                <span>{item.name}</span>
              {/if}
              {#if item.state === "failed"}<small title={item.error}>{item.error}</small>{/if}
            </span>
            <span class="state">
              {#if item.state === "queued"}
                <small>Waiting</small>
              {:else if item.state === "sending"}
                <small>{percent(item)}</small>
                <span class="ring" style="--sent: {item.sent}" aria-hidden="true"></span>
              {:else if item.state === "processing"}
                <small>Processing</small>
                <span class="ring is-spinning" aria-hidden="true"></span>
              {:else if item.state === "done"}
                <CircleCheck class="ok" aria-hidden="true" />
              {:else}
                {#if item.source}
                  <button type="button" class="icon" aria-label="Retry {item.name}" title="Retry" onclick={() => queue.retry(item.key)}><RotateCw aria-hidden="true" /></button>
                {/if}
                <CircleAlert class="bad" aria-hidden="true" />
              {/if}
            </span>
          </li>
        {/each}
      </ul>
    {/if}
  </section>
{/if}

<style>
  .uploads {
    position: fixed;
    right: 24px;
    bottom: 0;
    z-index: 5;
    width: min(360px, calc(100vw - 32px));
    border: 1px solid var(--line);
    border-bottom: 0;
    border-radius: var(--radius) var(--radius) 0 0;
    background: var(--card);
    box-shadow: var(--shadow-pop);
    overflow: hidden;
    font-size: 13px;
  }
  header {
    display: flex;
    align-items: center;
    gap: 4px;
    height: 48px;
    padding: 0 8px 0 16px;
    background: var(--dock);
  }
  header strong {
    flex: 1;
    font-weight: 600;
  }
  .icon {
    display: inline-grid;
    place-items: center;
    width: 30px;
    height: 30px;
    padding: 0;
    border: 0;
    border-radius: 50%;
    background: transparent;
    color: var(--ink-2);
    cursor: pointer;
  }
  .icon:hover {
    background: var(--active);
  }
  .icon:focus-visible {
    outline: none;
    box-shadow: 0 0 0 2px var(--accent);
  }
  :global(svg) {
    width: 16px;
    height: 16px;
  }
  .state :global(svg) {
    width: 18px;
    height: 18px;
  }
  .icon :global(svg) {
    transition: transform 0.15s ease;
  }
  .is-flipped :global(svg) {
    transform: rotate(180deg);
  }
  .bar {
    height: 3px;
    background: var(--active);
  }
  .bar > span {
    display: block;
    height: 100%;
    background: var(--accent);
    transition: width 0.2s ease;
  }
  ul {
    max-height: min(320px, 50vh);
    margin: 0;
    padding: 4px 0;
    list-style: none;
    overflow-y: auto;
  }
  li {
    display: flex;
    align-items: center;
    gap: 12px;
    min-height: 44px;
    padding: 4px 12px 4px 16px;
  }
  li:hover {
    background: var(--hover);
  }
  li > :global(svg) {
    flex: none;
    color: var(--docx);
  }
  li.kind-pptx > :global(svg) {
    color: var(--pptx);
  }
  li.kind-xlsx > :global(svg) {
    color: var(--xlsx);
  }
  .name {
    display: flex;
    flex: 1;
    flex-direction: column;
    min-width: 0;
  }
  .name > a,
  .name > span,
  .name > small {
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .name > a {
    color: var(--ink);
    text-decoration: none;
  }
  .name > a:hover {
    text-decoration: underline;
  }
  .is-failed .name > span {
    color: var(--ink-2);
  }
  .name > small {
    color: var(--danger);
    font-size: 12px;
  }
  .state {
    display: flex;
    flex: none;
    align-items: center;
    gap: 8px;
    color: var(--ink-3);
    font-size: 12px;
    font-variant-numeric: tabular-nums;
  }
  .state :global(.ok) {
    color: var(--xlsx);
  }
  .state :global(.bad) {
    color: var(--danger);
  }
  .ring {
    width: 18px;
    height: 18px;
    border-radius: 50%;
    background: conic-gradient(var(--accent) calc(var(--sent, 0) * 360deg), var(--active) 0);
    mask: radial-gradient(circle, transparent 5.5px, #000 6px);
  }
  .ring.is-spinning {
    background: conic-gradient(var(--accent) 90deg, var(--active) 0);
    animation: spin 0.9s linear infinite;
  }
  @keyframes spin {
    to {
      transform: rotate(1turn);
    }
  }
  @media (prefers-reduced-motion: reduce) {
    .ring.is-spinning {
      animation: none;
    }
  }
</style>
