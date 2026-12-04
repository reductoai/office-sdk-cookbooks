<script lang="ts">
  import Minus from "@lucide/svelte/icons/minus";
  import Plus from "@lucide/svelte/icons/plus";
  import {
    NumberInput,
    NumberInputControl,
    NumberInputDecrement,
    NumberInputGroup,
    NumberInputIncrement,
  } from "@ui-sdk/svelte/number-input";
  import { ToolbarInput } from "@ui-sdk/svelte/toolbar";

  let { value, onCommit }: { value: number | null | undefined; onCommit: (size: number) => void } = $props();
  let draft = $state<number | null>(null);
</script>

<NumberInput
  class="size"
  value={draft ?? value ?? null}
  min={1}
  max={409}
  step={1}
  smallStep={0.5}
  onValueChange={(next) => (draft = next)}
  onValueCommit={(size) => {
    draft = null;
    if (size) onCommit(size);
  }}
>
  <NumberInputGroup class="size-group">
    <NumberInputDecrement class="size-step" aria-label="Smaller">
      <Minus aria-hidden="true" />
    </NumberInputDecrement>
    <ToolbarInput>
      {#snippet render({ props })}
        <NumberInputControl {...props} class="size-field" aria-label="Font size" />
      {/snippet}
    </ToolbarInput>
    <NumberInputIncrement class="size-step" aria-label="Larger">
      <Plus aria-hidden="true" />
    </NumberInputIncrement>
  </NumberInputGroup>
</NumberInput>
