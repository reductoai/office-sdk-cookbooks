<script lang="ts">
  import { Checkbox, CheckboxIndicator } from "@ui-sdk/svelte/checkbox";
  import { Check } from "lucide-svelte";
  import Row from "./Row.svelte";

  /** A checkbox option: its label in the label column, the box in the control column. */
  let {
    label,
    checked,
    sub = false,
    onChange,
  }: { label: string; checked: boolean; sub?: boolean; onChange: (checked: boolean) => void } = $props();
</script>

<Row {label} {sub}>
  <Checkbox class="checkbox" aria-label={label} {checked} onCheckedChange={(next) => onChange(next === true)}>
    <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
  </Checkbox>
</Row>
