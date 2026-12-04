<script lang="ts">
  import { highlightJs } from "./highlight.ts";
  import type { ActivityGroup, ActivityRow } from "./activity.ts";

  const STICK_SLACK = 120;

  let { groups, hint }: { groups: ActivityGroup[]; hint: string } = $props();

  let stuck = true;
  let open = $state<string | null>(null);

  const clock = new Intl.DateTimeFormat(undefined, { hour: "numeric", minute: "2-digit" });
  const day = new Intl.DateTimeFormat(undefined, { weekday: "short", day: "numeric", month: "short" });

  function span(group: ActivityGroup): string {
    const from = clock.format(group.from);
    const to = clock.format(group.to);
    if (from === to) return from;
    const period = /\s*\D+$/.exec(to)?.[0];
    return `${period && from.endsWith(period) ? from.slice(0, -period.length) : from} – ${to}`;
  }

  function heading(session: { at: number; newDay: boolean }): string {
    const time = clock.format(session.at);
    return session.newDay ? `${day.format(session.at)}, ${time}` : time;
  }

  function toggle(row: ActivityRow): void {
    if (row.exec) open = open === row.key ? null : row.key;
  }

  function output(row: ActivityRow): string {
    return (row.exec?.result ?? "")
      .split("\n")
      .filter((line) => line.trim() !== "[image]")
      .join("\n")
      .trimEnd();
  }

  /* Rows render before attachments run, so the new height is already there. */
  function stickToEnd(log: HTMLElement): void {
    void groups;
    if (stuck) log.scrollTop = log.scrollHeight;
  }

  function onScroll(event: Event & { currentTarget: HTMLElement }): void {
    const log = event.currentTarget;
    stuck = log.scrollHeight - log.scrollTop - log.clientHeight < STICK_SLACK;
  }
</script>

<div class="activity" {@attach stickToEnd} onscroll={onScroll}>
  {#if groups.length === 0}
    <p class="empty-hint">{hint}</p>
  {/if}
  {#each groups as group (group.key)}
    {#if group.session}
      <div class="session">{heading(group.session)}</div>
    {/if}
    <section class="group" aria-label={`${group.author}, ${span(group)}`}>
      <header class="who">
        <span class="name">{group.author}</span>
        <span class="time">{span(group)}</span>
      </header>
      {#each group.rows as row (row.key)}
        <button
          type="button"
          class="row is-{row.tone}"
          class:is-open={open === row.key}
          disabled={!row.exec}
          aria-expanded={row.exec ? open === row.key : undefined}
          onclick={() => toggle(row)}
        >
          <span class="text">
            {row.text}{#if row.tone === "failed"}<span class="failed">· failed</span>{/if}
            {#if row.detail}<span class="detail">{row.detail}</span>{/if}
          </span>
          {#if row.version}<span class="version">{row.version}</span>{/if}
        </button>
        {#if open === row.key && row.exec}
          {@const painted = highlightJs(row.exec.code.trim())}
          {@const result = output(row)}
          <div class="call">
            <pre class="code">{#if painted}{@html painted}{:else}{row.exec.code.trim()}{/if}</pre>
            {#if result}<pre class="result">{result}</pre>{/if}
            {#if row.exec.renders.length}
              <div class="renders">
                {#each row.exec.renders as render (render.url)}
                  <a href={render.url} target="_blank" rel="noreferrer" title={`Page ${render.page}`}>
                    <img src={render.url} alt={`Page ${render.page}`} />
                  </a>
                {/each}
              </div>
            {/if}
            <span class="took">{(row.exec.ms / 1000).toFixed(1)}s</span>
          </div>
        {/if}
      {/each}
    </section>
  {/each}
</div>

<style>
  .activity {
    height: 100%;
    min-height: 0;
    overflow: auto;
    padding: 4px 0 32px;
    font-size: 13px;
    line-height: 1.45;
  }
  .session {
    padding: 18px 16px 4px;
    color: var(--rd-ink-3);
    font-size: 11.5px;
    font-variant-numeric: tabular-nums;
  }
  .session:first-child {
    padding-top: 12px;
  }
  .group {
    padding: 6px 0 4px;
  }
  .who {
    display: flex;
    align-items: baseline;
    gap: 8px;
    padding: 2px 16px;
  }
  .name {
    flex: 1;
    min-width: 0;
    overflow: hidden;
    color: var(--rd-ink);
    font-weight: 550;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .time,
  .version,
  .took {
    flex: none;
    color: var(--rd-ink-3);
    font-size: 11.5px;
    font-variant-numeric: tabular-nums;
  }
  .row {
    display: flex;
    align-items: baseline;
    gap: 8px;
    width: 100%;
    padding: 2px 16px 2px 28px;
    border: 0;
    background: transparent;
    color: var(--rd-ink-2);
    font: inherit;
    text-align: left;
  }
  .row:not(:disabled) {
    cursor: pointer;
  }
  .row:not(:disabled):hover,
  .row.is-open {
    background: color-mix(in srgb, var(--rd-canvas) 70%, transparent);
    color: var(--rd-ink);
  }
  .row:disabled {
    cursor: default;
  }
  .row.is-read,
  .row.is-note {
    color: var(--rd-ink-3);
  }
  .row.is-running .text {
    animation: pulse 1.4s ease-in-out infinite;
  }
  .text {
    flex: 1;
    min-width: 0;
    overflow-wrap: anywhere;
  }
  .failed {
    margin-left: 0.3em;
    color: var(--rd-red);
  }
  .detail {
    display: block;
    margin-top: 1px;
    color: var(--rd-ink-3);
    font-size: 12px;
  }
  .call {
    display: grid;
    gap: 6px;
    margin: 2px 16px 8px 28px;
  }
  .code,
  .result {
    max-height: 240px;
    margin: 0;
    overflow: auto;
    padding: 8px 10px;
    border-radius: var(--rd-radius-sm);
    background: var(--rd-canvas);
    font: 11px/1.55 var(--rd-font-mono);
    white-space: pre-wrap;
    overflow-wrap: anywhere;
  }
  .code {
    color: var(--rd-ink);
  }
  .result {
    color: var(--rd-ink-2);
  }
  .renders {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
  }
  .renders img {
    display: block;
    width: 96px;
    border-radius: 3px;
    box-shadow: 0 0 0 1px var(--rd-line-strong);
  }
  .took {
    justify-self: end;
  }
  .empty-hint {
    margin: 2.5rem 16px 0;
    color: var(--rd-ink-3);
    font-size: 12.5px;
    text-align: center;
  }
  @keyframes pulse {
    50% {
      opacity: 0.45;
    }
  }
</style>
