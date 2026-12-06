<script lang="ts">
  import { SYMBOL_SIZE, type CheckMark, type SymbolKind, type SymbolState } from "../core/components/index.ts";
  import Picker from "./Picker.svelte";
  import Row from "./Row.svelte";

  let { symbol, onCommit }: { symbol: SymbolState; onCommit: (next: SymbolState) => void } = $props();

  const KINDS = [
    { value: "harvey", label: "Harvey ball" },
    { value: "check", label: "Checkbox" },
  ];
  const FILLS = [
    { value: "0", label: "○ Empty" },
    { value: "0.25", label: "◔ One quarter" },
    { value: "0.5", label: "◑ Half" },
    { value: "0.75", label: "◕ Three quarters" },
    { value: "1", label: "● Full" },
  ];
  const MARKS = [
    { value: "check", label: "✓ Tick" },
    { value: "cross", label: "✗ Cross" },
    { value: "empty", label: "☐ Empty" },
  ];

  const SIZES = [10, 12, 14, 18, 20, 24, 28];

  const fillValue = $derived(String(Math.round(symbol.fill * 4) / 4));
  const size = $derived(symbol.sizePt ?? SYMBOL_SIZE[symbol.kind]);
  const sizeValue = $derived(String(size));
  // The usual sizes, and the symbol's own when it is another.
  const sizes = $derived([...new Set([...SIZES, size])].sort((a, b) => a - b).map((n) => ({ value: String(n), label: `${n} pt` })));
</script>

<div class="cc-stack">
  <section class="cc-section">
    <span class="cc-section-title">Symbol</span>
    <Row label="Type">
      <Picker
        label="Symbol type"
        value={symbol.kind}
        options={KINDS}
        onChange={(v) => onCommit({ ...symbol, kind: v as SymbolKind })}
      />
    </Row>
    {#if symbol.kind === "harvey"}
      <Row label="Fill">
        <Picker
          label="Harvey ball fill"
          value={fillValue}
          options={FILLS}
          onChange={(v) => onCommit({ ...symbol, fill: Number(v) })}
        />
      </Row>
    {:else}
      <Row label="Mark">
        <Picker
          label="Checkbox mark"
          value={symbol.mark}
          options={MARKS}
          onChange={(v) => onCommit({ ...symbol, mark: v as CheckMark })}
        />
      </Row>
    {/if}
    <Row label="Size">
      <Picker
        label="Symbol size"
        value={sizeValue}
        options={sizes}
        onChange={(v) => onCommit({ ...symbol, sizePt: Number(v) })}
      />
    </Row>
    <p class="cc-muted">Size sets the symbol; dragging the frame recentres it without scaling.</p>
  </section>
</div>
