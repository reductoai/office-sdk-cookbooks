<script lang="ts">
  import type { Snippet } from "svelte";
  import { type LucideIcon, useBar } from "./bar.ts";

  let { icon: Icon, label, trail }: { icon: LucideIcon; label: string; trail?: Snippet } = $props();
  const bar = useBar();
</script>

<Icon class="glyph" aria-hidden="true" />
{#if bar.labels}<span class="label">{label}</span>{/if}
{@render trail?.()}
