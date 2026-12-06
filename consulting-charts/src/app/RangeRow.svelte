<script lang="ts">
  import { Input } from "@ui-sdk/svelte/input";
  import Row from "./Row.svelte";

  /** An axis range: min and max fields, each automatic when empty. */
  let {
    label,
    min,
    max,
    onChange,
  }: {
    label: string;
    min: number | undefined;
    max: number | undefined;
    onChange: (min: number | undefined, max: number | undefined) => void;
  } = $props();

  const show = (v: number | undefined) => (v === undefined ? "" : String(v));

  /** A field's number: empty is automatic; text that is not a number yet (a lone "-") is not committed. */
  function parse(text: string): number | undefined | null {
    const t = text.trim();
    if (t === "") return undefined;
    const n = Number(t);
    return Number.isFinite(n) ? n : null;
  }

  function commit(which: "min" | "max", text: string) {
    const v = parse(text);
    if (v === null) return;
    const lo = which === "min" ? v : min;
    const hi = which === "max" ? v : max;
    if (lo !== undefined && hi !== undefined && lo >= hi) return;
    onChange(lo, hi);
  }
</script>

<Row {label}>
  <Input
    class="cc-input-sm"
    aria-label={label + " min"}
    placeholder="auto"
    inputmode="decimal"
    value={show(min)}
    onValueChange={(t) => commit("min", t)}
  />
  <span class="cc-muted" aria-hidden="true">to</span>
  <Input
    class="cc-input-sm"
    aria-label={label + " max"}
    placeholder="auto"
    inputmode="decimal"
    value={show(max)}
    onValueChange={(t) => commit("max", t)}
  />
</Row>
