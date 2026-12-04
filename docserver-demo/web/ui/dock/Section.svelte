<script lang="ts">
  import type { Snippet } from "svelte";
  import { ToolbarGroup } from "@ui-sdk/svelte/toolbar";
  import { useBar } from "./bar.ts";

  let { label, children }: { label: string; children: Snippet } = $props();
  const bar = useBar();
</script>

<ToolbarGroup class="section" aria-label={label}>
  {#if bar.labels}<span class="section-title" aria-hidden="true">{label}</span>{/if}
  {@render children()}
</ToolbarGroup>
