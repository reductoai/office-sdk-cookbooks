<script lang="ts" generics="T extends string">
  import { Check, ChevronDown } from "@lucide/svelte";
  import {
    Select,
    SelectContent,
    SelectItem,
    SelectItemIndicator,
    SelectItemText,
    SelectTrigger,
    SelectValue,
  } from "@ui-sdk/svelte/select";

  let {
    value,
    items,
    ariaLabel,
    onChange,
  }: {
    value: T;
    items: readonly { value: T; label: string }[];
    ariaLabel: string;
    onChange: (value: T) => void;
  } = $props();
</script>

<Select items={[...items]} {value} onValueChange={(next) => next != null && onChange(next as T)}>
  <SelectTrigger class="select-trigger" aria-label={ariaLabel}>
    <SelectValue class="menu-text" />
    <ChevronDown class="caret" aria-hidden="true" />
  </SelectTrigger>
  <SelectContent class="menu" sideOffset={6} align="end">
    {#each items as item (item.value)}
      <SelectItem class="menu-item" value={item.value}>
        <SelectItemText class="menu-text">{item.label}</SelectItemText>
        <SelectItemIndicator class="menu-check"><Check aria-hidden="true" /></SelectItemIndicator>
      </SelectItem>
    {/each}
  </SelectContent>
</Select>
