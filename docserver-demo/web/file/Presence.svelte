<script lang="ts">
  import { initials } from "../lib/people.ts";

  type Person = { name: string; color: string };

  let {
    link,
    people,
    count,
    label,
  }: {
    link: "connecting" | "open" | "closed";
    /** You first, then everyone else with the file open. */
    people: Person[];
    count: number;
    label: string;
  } = $props();

  const SHOWN = 3;
  const shown = $derived(people.slice(0, SHOWN));
  const more = $derived(Math.max(count, people.length) - shown.length);

  function mark(name: string): string {
    return name.includes("@") ? initials(name) : name.slice(0, 1).toUpperCase() || "?";
  }
</script>

<span class="presence is-{link}" title={label} aria-label={label} role="status">
  {#if link === "open" && shown.length > 0}
    <span class="stack">
      {#each shown as person, i (person.name)}
        <span class="face" style:--face={person.color} style:z-index={SHOWN - i}>{mark(person.name)}</span>
      {/each}
      {#if more > 0}<span class="face is-more">+{more}</span>{/if}
    </span>
  {:else}
    <span class="dot"></span>
  {/if}
</span>

<style>
  .presence {
    display: inline-flex;
    align-items: center;
    height: 28px;
    padding: 0 4px;
  }
  .stack {
    display: inline-flex;
    flex-direction: row;
  }
  .face {
    display: inline-grid;
    place-items: center;
    box-sizing: border-box;
    width: 24px;
    height: 24px;
    margin-left: -6px;
    border: 2px solid var(--dock);
    border-radius: 50%;
    background: var(--face);
    color: #fff;
    font-size: 9.5px;
    font-weight: 600;
    line-height: 1;
    letter-spacing: 0.02em;
    position: relative;
  }
  .face:first-child {
    margin-left: 0;
  }
  .face.is-more {
    background: var(--active);
    color: var(--ink-2);
    font-variant-numeric: tabular-nums;
  }
  .dot {
    width: 7px;
    height: 7px;
    margin: 0 4px;
    border-radius: 50%;
    background: var(--ink-3);
  }
  .is-connecting .dot {
    background: var(--pptx);
    animation: pulse 1.2s ease-in-out infinite;
  }
  @keyframes pulse {
    50% {
      opacity: 0.35;
    }
  }
  @media (prefers-reduced-motion: reduce) {
    .is-connecting .dot {
      animation: none;
    }
  }
</style>
