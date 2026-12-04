<script lang="ts">
  import type { Snippet } from "svelte";
  import ChevronDown from "@lucide/svelte/icons/chevron-down";
  import { Menu, MenuContent, MenuTrigger } from "@ui-sdk/svelte/menu";
  import { ToolbarButton } from "@ui-sdk/svelte/toolbar";
  import { TooltipTrigger } from "@ui-sdk/svelte/tooltip";
  import { type LucideIcon, MENU_SIDE, useBar } from "./bar.ts";
  import Face from "./Face.svelte";

  /* A menu off the bar: insert a table, pick a border. `swatch` draws the current colour under the icon. */
  let {
    icon,
    label,
    onAction,
    swatch,
    children,
  }: {
    icon: LucideIcon;
    label: string;
    onAction?: (value: string) => void;
    swatch?: string | null;
    children: Snippet;
  } = $props();
  const bar = useBar();
</script>

{#snippet trail()}
  {#if swatch !== undefined}<span class="swatch-bar" style:background={swatch ?? "transparent"}></span>{/if}
  {#if bar.labels}<ChevronDown class="caret" aria-hidden="true" />{/if}
{/snippet}

<Menu {onAction}>
  <ToolbarButton class="tool drop" aria-label={label}>
    {#snippet render({ props })}
      <MenuTrigger {...props}>
        {#snippet render({ props: inner })}
          <TooltipTrigger {...inner} controller={bar.tip} payload={label}>
            <Face {icon} {label} {trail} />
          </TooltipTrigger>
        {/snippet}
      </MenuTrigger>
    {/snippet}
  </ToolbarButton>
  <MenuContent class="menu" side={MENU_SIDE[bar.dock]} align="start" sideOffset={8}>
    {@render children()}
  </MenuContent>
</Menu>
