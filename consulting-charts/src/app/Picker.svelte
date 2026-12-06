<script lang="ts">
  import { Check, ChevronDown } from "lucide-svelte";
  import {
    Select,
    SelectContent,
    SelectItem,
    SelectItemIndicator,
    SelectTrigger,
    SelectValue,
  } from "@ui-sdk/svelte/select";

  type Option = { value: string; label: string };

  let {
    value,
    options,
    label,
    compact = false,
    triggerClass,
    onChange,
  }: {
    value: string;
    options: Option[];
    label: string;
    compact?: boolean;
    /** The trigger's class, in place of the field look. */
    triggerClass?: string;
    onChange: (value: string) => void;
  } = $props();

  // The list renders inside a wrapping <label>, whose activation would click the trigger and reopen it.
  const keepLabelOut = (event: MouseEvent) => event.preventDefault();
</script>

<Select
  items={options}
  {value}
  onValueChange={(next) => {
    if (typeof next === "string") onChange(next);
  }}
>
  <SelectTrigger class={triggerClass ?? (compact ? "picker picker-compact" : "picker")} aria-label={label}>
    <SelectValue class="picker-value" />
    <ChevronDown class="caret" aria-hidden="true" />
  </SelectTrigger>
  <SelectContent class="menu picker-menu" sideOffset={4} onclick={keepLabelOut}>
    {#each options as option (option.value)}
      <SelectItem class="menu-item" value={option.value}>
        <span class="menu-text">{option.label}</span>
        <SelectItemIndicator class="menu-check">
          <Check aria-hidden="true" />
        </SelectItemIndicator>
      </SelectItem>
    {/each}
  </SelectContent>
</Select>
