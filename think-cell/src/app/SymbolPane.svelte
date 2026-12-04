<script lang="ts">
  import { SYMBOL_SIZE, type CheckMark, type SymbolKind, type SymbolState } from "../core/components/index.ts";
  import Picker from "./Picker.svelte";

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

  const SIZES = [10, 12, 14.75, 18, 20, 24, 28].map((n) => ({ value: String(n), label: `${n} pt` }));

  const fillValue = $derived(String(Math.round(symbol.fill * 4) / 4));
  const sizeValue = $derived(String(symbol.sizePt ?? SYMBOL_SIZE[symbol.kind]));
</script>

<div class="tc-stack">
  <section class="tc-section">
    <span class="tc-section-title">Symbol</span>
    <div class="tc-arrow-row">
      <span class="tc-muted">Type</span>
      <Picker
        label="Symbol type"
        value={symbol.kind}
        options={KINDS}
        onChange={(v) => onCommit({ ...symbol, kind: v as SymbolKind })}
      />
    </div>
    {#if symbol.kind === "harvey"}
      <div class="tc-arrow-row">
        <span class="tc-muted">Fill</span>
        <Picker
          label="Harvey ball fill"
          value={fillValue}
          options={FILLS}
          onChange={(v) => onCommit({ ...symbol, fill: Number(v) })}
        />
      </div>
    {:else}
      <div class="tc-arrow-row">
        <span class="tc-muted">Mark</span>
        <Picker
          label="Checkbox mark"
          value={symbol.mark}
          options={MARKS}
          onChange={(v) => onCommit({ ...symbol, mark: v as CheckMark })}
        />
      </div>
    {/if}
    <div class="tc-arrow-row">
      <span class="tc-muted">Size</span>
      <Picker
        label="Symbol size"
        value={sizeValue}
        options={SIZES}
        onChange={(v) => onCommit({ ...symbol, sizePt: Number(v) })}
      />
    </div>
    <div class="tc-muted">Size sets the symbol; dragging the frame recentres it without scaling.</div>
  </section>
</div>
