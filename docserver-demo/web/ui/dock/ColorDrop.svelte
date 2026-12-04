<script lang="ts">
  import { MenuGroup, MenuGroupLabel, MenuItem, MenuSeparator } from "@ui-sdk/svelte/menu";
  import { type LucideIcon, SWATCHES, type Swatch } from "./bar.ts";
  import Drop from "./Drop.svelte";

  /* A swatch grid; `none` adds a row that clears the colour, and picks the value "none". */
  let {
    icon,
    label,
    swatch,
    swatches = SWATCHES,
    none,
    onPick,
  }: {
    icon: LucideIcon;
    label: string;
    swatch: string | null | undefined;
    swatches?: readonly Swatch[];
    none?: string;
    onPick: (value: string) => void;
  } = $props();
</script>

<Drop {icon} {label} swatch={swatch ?? null} onAction={onPick}>
  <MenuGroup>
    <MenuGroupLabel class="menu-label">{label}</MenuGroupLabel>
    <div class="swatches">
      {#each swatches as each (each.hex)}
        <MenuItem class="swatch" value={each.value ?? each.hex} aria-label={each.label} label={each.label}>
          <span style:background={each.hex}></span>
        </MenuItem>
      {/each}
    </div>
  </MenuGroup>
  {#if none}
    <MenuSeparator class="menu-sep" />
    <MenuItem class="menu-item" value="none">{none}</MenuItem>
  {/if}
</Drop>
