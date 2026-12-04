<script lang="ts">
  import { Moon, Sun } from "@lucide/svelte";
  import { Menu, MenuContent, MenuTrigger } from "@ui-sdk/svelte/menu";
  import { theme } from "../../lib/theme.svelte.ts";
  import ThemeGroup from "./ThemeGroup.svelte";

  const Icon = $derived(theme.scheme === "dark" ? Moon : Sun);
</script>

<Menu>
  <MenuTrigger class="home-button" aria-label="Appearance" title="Appearance">
    <Icon aria-hidden="true" />
  </MenuTrigger>
  <MenuContent class="menu" side="bottom" align="end" sideOffset={8}>
    <ThemeGroup />
  </MenuContent>
</Menu>
