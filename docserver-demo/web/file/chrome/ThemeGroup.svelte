<script lang="ts">
  import { Check, FileText, Monitor, Moon, Sun } from "@lucide/svelte";
  import {
    MenuCheckboxItem,
    MenuGroupLabel,
    MenuItemIcon,
    MenuItemIndicator,
    MenuRadioGroup,
    MenuRadioItem,
  } from "@ui-sdk/svelte/menu";
  import { theme } from "../../lib/theme.svelte.ts";

  /* The Appearance group, for any menu. */
  const ITEMS = [
    { value: "system", label: "Match system", icon: Monitor },
    { value: "light", label: "Light", icon: Sun },
    { value: "dark", label: "Dark", icon: Moon },
  ] as const;
</script>

<MenuRadioGroup value={theme.choice} onValueChange={(next) => theme.set(next)}>
  <MenuGroupLabel class="menu-label">Appearance</MenuGroupLabel>
  {#each ITEMS as { value, label, icon: Icon } (value)}
    <MenuRadioItem class="menu-item" {value} closeOnSelect>
      <MenuItemIcon class="menu-icon"><Icon /></MenuItemIcon>
      <span class="menu-text">{label}</span>
      <MenuItemIndicator class="menu-check"><Check aria-hidden="true" /></MenuItemIndicator>
    </MenuRadioItem>
  {/each}
</MenuRadioGroup>
<MenuCheckboxItem
  class="menu-item"
  value="dark-canvas"
  checked={theme.darkCanvas}
  disabled={theme.scheme === "light"}
  onCheckedChange={(on) => theme.setDarkCanvas(on)}
>
  <MenuItemIcon class="menu-icon"><FileText /></MenuItemIcon>
  <span class="menu-text">Dark pages and sheets</span>
  <MenuItemIndicator class="menu-check"><Check aria-hidden="true" /></MenuItemIndicator>
</MenuCheckboxItem>
