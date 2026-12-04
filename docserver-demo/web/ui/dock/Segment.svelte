<script lang="ts" generics="V extends string">
  import { Toggle, ToggleGroup } from "@ui-sdk/svelte/toggle";
  import { TooltipTrigger } from "@ui-sdk/svelte/tooltip";
  import { type LucideIcon, useBar, valueIn } from "./bar.ts";
  import Face from "./Face.svelte";

  /* One of a few, as a row of toggles: alignment. */
  let {
    label,
    items,
    value,
    onChange,
  }: {
    label: string;
    items: readonly { value: V; label: string; icon: LucideIcon }[];
    value: string | null | undefined;
    onChange: (value: V | undefined) => void;
  } = $props();
  const bar = useBar();
  const pressed = $derived(items.some((item) => item.value === value) ? [value as string] : []);
</script>

<ToggleGroup
  class="segment"
  aria-label={label}
  orientation={bar.vertical ? "vertical" : "horizontal"}
  value={pressed}
  onValueChange={([next]) => onChange(valueIn(items, next))}
>
  {#each items as item (item.value)}
    <Toggle class="tool" value={item.value} aria-label={item.label}>
      {#snippet render({ props })}
        <TooltipTrigger {...props} controller={bar.tip} payload={item.label}>
          <Face icon={item.icon} label={item.label} />
        </TooltipTrigger>
      {/snippet}
    </Toggle>
  {/each}
</ToggleGroup>
