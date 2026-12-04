<script lang="ts" module>
  export interface SideTab {
    id: string;
    label: string;
    /** A small figure beside the label, such as an item count. */
    count?: number;
  }
</script>

<script lang="ts">
  import type { Snippet } from "svelte";
  import { Tabs, TabsIndicator, TabsList, TabsPanel, TabsTab } from "@ui-sdk/svelte/tabs";

  /* The side card: one panel per tab, all kept mounted so scroll and state survive a switch. */
  let {
    tabs,
    value = $bindable(),
    label = "Side pane",
    panel,
    actions,
  }: {
    tabs: readonly SideTab[];
    value?: string;
    label?: string;
    panel: Snippet<[string]>;
    /** Buttons at the end of the tab row, such as expand and close. */
    actions?: Snippet;
  } = $props();

  const current = $derived(tabs.some((tab) => tab.id === value) ? value : tabs[0]?.id);
</script>

<Tabs class="side-pane" value={current} onValueChange={(next) => next && (value = next)}>
  <div class="side-head">
    <TabsList class="side-tabs" aria-label={label}>
      {#each tabs as tab (tab.id)}
        <TabsTab class="side-tab" value={tab.id}>
          {tab.label}
          {#if tab.count}<span class="side-tab-count">{tab.count}</span>{/if}
        </TabsTab>
      {/each}
      <TabsIndicator class="side-indicator" />
    </TabsList>
    {#if actions}<div class="side-actions">{@render actions()}</div>{/if}
  </div>
  {#each tabs as tab (tab.id)}
    <TabsPanel class="side-panel" value={tab.id} keepMounted>
      {@render panel(tab.id)}
    </TabsPanel>
  {/each}
</Tabs>
