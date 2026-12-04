<script lang="ts">
  import { Toggle } from "@ui-sdk/svelte/toggle";
  import { TooltipTrigger } from "@ui-sdk/svelte/tooltip";
  import { type LucideIcon, useBar } from "./bar.ts";
  import Face from "./Face.svelte";

  /* A toggle on the bar: bold, track changes, filter. */
  let {
    icon,
    label,
    pressed,
    onPress,
  }: { icon: LucideIcon; label: string; pressed: boolean; onPress: (pressed: boolean) => void } = $props();
  const bar = useBar();
</script>

<Toggle class="tool" aria-label={label} {pressed} onPressedChange={onPress}>
  {#snippet render({ props })}
    <TooltipTrigger {...props} controller={bar.tip} payload={label}>
      <Face {icon} {label} />
    </TooltipTrigger>
  {/snippet}
</Toggle>
