<script lang="ts">
  import { Check } from "@lucide/svelte";
  import {
    MenuGroupLabel,
    MenuItemIcon,
    MenuItemIndicator,
    MenuRadioGroup,
    MenuRadioItem,
    MenuShortcut,
  } from "@ui-sdk/svelte/menu";
  import { useShortcutHint } from "@ui-sdk/svelte/shortcuts";
  import type { Dock } from "../../lib/dock.svelte.ts";
  import { DOCK_ITEMS, DOCK_KEYS } from "./dock-items.ts";

  let { dock, onDock }: { dock: Dock; onDock: (dock: string | null) => void } = $props();
  const hint = useShortcutHint(DOCK_KEYS);
</script>

<MenuRadioGroup value={dock} onValueChange={onDock}>
  <MenuGroupLabel class="menu-label">Toolbar position</MenuGroupLabel>
  {#each DOCK_ITEMS as { value, label, icon: Icon } (value)}
    <MenuRadioItem class="menu-item" {value} closeOnSelect>
      <MenuItemIcon class="menu-icon"><Icon /></MenuItemIcon>
      <span class="menu-text">{label}</span>
      {#if value === dock}<MenuShortcut class="menu-shortcut">{hint.text}</MenuShortcut>{/if}
      <MenuItemIndicator class="menu-check"><Check aria-hidden="true" /></MenuItemIndicator>
    </MenuRadioItem>
  {/each}
</MenuRadioGroup>
