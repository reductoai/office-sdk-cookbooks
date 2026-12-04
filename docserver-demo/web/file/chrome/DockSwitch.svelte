<script lang="ts">
  import { SegmentedControl, SegmentedControlIndicator, SegmentedControlItem } from "@ui-sdk/svelte/segmented-control";
  import { useShortcutHint } from "@ui-sdk/svelte/shortcuts";
  import type { Dock } from "../../lib/dock.svelte.ts";
  import { DOCK_ITEMS, DOCK_KEYS } from "./dock-items.ts";

  let { dock, onDock }: { dock: Dock; onDock: (dock: string | null) => void } = $props();
  const hint = useShortcutHint(DOCK_KEYS);
</script>

<SegmentedControl
  class="dock-switch"
  aria-label="Toolbar position"
  aria-keyshortcuts={hint.ariaKeyshortcuts}
  title="Toolbar position ({hint.text} cycles)"
  value={dock}
  onValueChange={onDock}
>
  <SegmentedControlIndicator />
  {#each DOCK_ITEMS as { value, label, icon: Icon } (value)}
    <SegmentedControlItem {value} aria-label={label}>
      <Icon aria-hidden="true" />
    </SegmentedControlItem>
  {/each}
</SegmentedControl>
