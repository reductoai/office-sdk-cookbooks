<script lang="ts">
  import type { NumberStyle } from "../core/components/index.ts";
  import CheckRow from "./CheckRow.svelte";
  import Picker from "./Picker.svelte";
  import Row from "./Row.svelte";

  /** The deck's number format, shown from the selected chart: a locale picker and thousands grouping. */
  let { style, onChange }: { style: NumberStyle; onChange: (style: NumberStyle) => void } = $props();

  const LOCALES = ["en-US", "en-GB", "de-DE", "fr-FR", "es-ES", "it-IT", "de-CH", "ja-JP"];
  const MARCH_1 = new Date(2025, 2, 1);

  let locale = $derived(style.locale ?? "en-US");
  let grouping = $derived(style.grouping ?? true);

  /** A locale as an example of what it prints: "1,234.5 · Mar 1". */
  function example(tag: string, group: boolean) {
    const n = new Intl.NumberFormat(tag, { minimumFractionDigits: 1, useGrouping: group }).format(1234.5);
    const d = new Intl.DateTimeFormat(tag, { day: "numeric", month: "short" }).format(MARCH_1);
    return `${n} · ${d} (${tag})`;
  }

  let options = $derived(
    [...new Set([...LOCALES, locale])].map((tag) => ({ value: tag, label: example(tag, grouping) })),
  );
</script>

<Row label="Number format">
  <Picker label="Number format" value={locale} {options} onChange={(tag) => onChange({ locale: tag, grouping })} />
</Row>
<CheckRow label="Thousands separator" checked={grouping} onChange={(on) => onChange({ locale, grouping: on })} />
<p class="cc-row-note">Applies to every chart in this deck</p>
