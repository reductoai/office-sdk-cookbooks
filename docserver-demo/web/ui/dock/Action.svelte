<script lang="ts">
  import { ToolbarButton } from "@ui-sdk/svelte/toolbar";
  import { TooltipTrigger } from "@ui-sdk/svelte/tooltip";
  import { type LucideIcon, useBar } from "./bar.ts";
  import Face from "./Face.svelte";

  let {
    icon,
    label,
    onClick,
    disabled,
  }: { icon: LucideIcon; label: string; onClick: () => void; disabled?: boolean } = $props();
  const bar = useBar();
</script>

<ToolbarButton class="tool" aria-label={label} {disabled} onclick={onClick}>
  {#snippet render({ props })}
    <TooltipTrigger {...props} controller={bar.tip} payload={label}>
      <Face {icon} {label} />
    </TooltipTrigger>
  {/snippet}
</ToolbarButton>
