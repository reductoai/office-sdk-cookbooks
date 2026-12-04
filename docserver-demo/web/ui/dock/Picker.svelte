<script lang="ts">
  import Check from "@lucide/svelte/icons/check";
  import ChevronDown from "@lucide/svelte/icons/chevron-down";
  import {
    Menu,
    MenuContent,
    MenuGroupLabel,
    MenuItemIndicator,
    MenuRadioGroup,
    MenuRadioItem,
    MenuTrigger,
  } from "@ui-sdk/svelte/menu";
  import { ToolbarButton } from "@ui-sdk/svelte/toolbar";
  import { TooltipTrigger } from "@ui-sdk/svelte/tooltip";
  import { type LucideIcon, MENU_SIDE, useBar } from "./bar.ts";
  import Face from "./Face.svelte";

  /* A named choice that shows its current value: paragraph style, font, layout. */
  let {
    icon,
    label,
    value,
    options,
    onPick,
    bare = false,
  }: {
    icon: LucideIcon;
    label: string;
    value: string;
    options: readonly { value: string; label: string; style?: string }[];
    onPick: (value: string) => void;
    /** Icon only on a horizontal bar: the value shows in the tooltip and the menu. */
    bare?: boolean;
  } = $props();
  const bar = useBar();
  const shown = $derived(options.find((option) => option.value === value)?.label ?? value);
</script>

{#snippet trail()}
  {#if !bar.vertical && !bare}<span class="picker-text">{shown}</span>{/if}
  {#if bar.dock === "top" || bar.labels}<ChevronDown class="caret" aria-hidden="true" />{/if}
{/snippet}

<Menu>
  <ToolbarButton class="tool drop format" aria-label={label}>
    {#snippet render({ props })}
      <MenuTrigger {...props}>
        {#snippet render({ props: inner })}
          <TooltipTrigger {...inner} controller={bar.tip} payload={`${label}: ${shown}`}>
            <Face {icon} label={bare ? label : shown} {trail} />
          </TooltipTrigger>
        {/snippet}
      </MenuTrigger>
    {/snippet}
  </ToolbarButton>
  <MenuContent class="menu" side={MENU_SIDE[bar.dock]} align="start" sideOffset={8}>
    <MenuRadioGroup {value} onValueChange={(next) => next && onPick(String(next))}>
      <MenuGroupLabel class="menu-label">{label}</MenuGroupLabel>
      {#each options as option (option.value)}
        <MenuRadioItem class="menu-item" value={option.value} style={option.style} closeOnSelect>
          <MenuItemIndicator class="menu-check">
            <Check aria-hidden="true" />
          </MenuItemIndicator>
          {option.label}
        </MenuRadioItem>
      {/each}
    </MenuRadioGroup>
  </MenuContent>
</Menu>
