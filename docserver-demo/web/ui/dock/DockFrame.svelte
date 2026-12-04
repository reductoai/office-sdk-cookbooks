<script lang="ts">
  import type { Snippet } from "svelte";
  import { Toolbar } from "@ui-sdk/svelte/toolbar";
  import { createTooltipController, Tooltip, TooltipContent } from "@ui-sdk/svelte/tooltip";
  import { type BarPlace, provideBar, TIP_SIDE } from "./bar.ts";

  /* The floating toolbar card: docked on top or bottom as a row, on a side as a column. */
  let {
    dock,
    labels = false,
    lead,
    trail,
    label,
    disabled,
    children,
  }: BarPlace & { label: string; disabled: boolean; children: Snippet } = $props();

  const tip = createTooltipController<string>();
  provideBar({
    get dock() {
      return dock;
    },
    get labels() {
      return labels;
    },
    tip,
  });
  const vertical = $derived(dock === "left" || dock === "right");
</script>

<aside
  class="dock"
  data-dock={dock}
  data-rail={vertical && !labels ? "" : undefined}
  data-labels={labels ? "" : undefined}
  data-joined={lead ? "" : undefined}
>
  {#if lead}<div class="dock-lead">{@render lead()}</div>{/if}
  <Toolbar class="bar" aria-label={label} orientation={vertical ? "vertical" : "horizontal"} {disabled}>
    {@render children()}
  </Toolbar>
  {#if lead}<div class="dock-trail">{@render trail?.()}</div>{/if}
  <Tooltip controller={tip} disabled={labels}>
    <TooltipContent class="tip" side={TIP_SIDE[dock]} sideOffset={8}>
      {#snippet children(state)}{state.payload}{/snippet}
    </TooltipContent>
  </Tooltip>
</aside>
