<script lang="ts">
  import { Input } from "@ui-sdk/svelte/input";
  import type { PieOrder, PieState } from "../core/components/index.ts";
  import type { Snippet } from "svelte";
  import Picker from "./Picker.svelte";
  import Row from "./Row.svelte";
  import { DECIMALS, decimalsValue } from "./decimals.ts";

  let {
    pie,
    onCommit,
    numberFormat,
  }: { pie: PieState; onCommit: (next: PieState) => void; numberFormat?: Snippet } = $props();

  const HOLES = [
    { value: "0", label: "Pie" },
    { value: "30", label: "Doughnut, small hole" },
    { value: "50", label: "Doughnut" },
    { value: "70", label: "Doughnut, thin ring" },
  ];
  const ORDERS: { value: PieOrder; label: string }[] = [
    { value: "sheet-cw", label: "Sheet order, clockwise" },
    { value: "sheet-ccw", label: "Sheet order, counterclockwise" },
    { value: "asc-cw", label: "Ascending, clockwise" },
    { value: "desc-cw", label: "Descending, clockwise" },
  ];
  const ROTATIONS = [0, 90, 180, 270].map((d) => ({ value: String(d), label: `${d}°` }));
  const CONTENT = [
    { value: "percent", label: "Percent" },
    { value: "value", label: "Value" },
    { value: "both", label: "Value and percent" },
  ];
  const CATEGORIES = [
    { value: "outside", label: "Beside slices" },
    { value: "legend", label: "Legend" },
    { value: "none", label: "Hidden" },
  ];

  const set = (patch: Partial<PieState>) => onCommit({ ...pie, ...patch });
  let pullOptions = $derived([
    { value: "", label: "None" },
    ...pie.slices.map((s) => ({ value: s.label, label: s.label })),
  ]);
  let holeOptions = $derived(
    HOLES.some((h) => Number(h.value) === pie.holePct)
      ? HOLES
      : [...HOLES, { value: String(pie.holePct), label: `Doughnut, ${pie.holePct}% hole` }],
  );
  let rotationOptions = $derived(
    ROTATIONS.some((r) => Number(r.value) === pie.rotation)
      ? ROTATIONS
      : [...ROTATIONS, { value: String(pie.rotation), label: `${pie.rotation}°` }],
  );
</script>

<div class="cc-stack">
  <section class="cc-section">
    <span class="cc-section-title">Chart</span>
    <Row label="Type">
      <Picker label="Pie type" value={String(pie.holePct)} options={holeOptions} onChange={(v) => set({ holePct: Number(v) })} />
    </Row>
    <Row label="Start angle">
      <Picker
        label="Start angle"
        value={String(pie.rotation)}
        options={rotationOptions}
        onChange={(v) => set({ rotation: Number(v) })}
      />
    </Row>
    <Row label="Slice order">
      <Picker label="Slice order" value={pie.order} options={ORDERS} onChange={(v) => set({ order: v as PieOrder })} />
    </Row>
    <Row label="Pull out slice">
      <Picker
        label="Pull out slice"
        value={pie.slices.some((s) => s.label === pie.pulled) ? pie.pulled! : ""}
        options={pullOptions}
        onChange={(v) => set({ pulled: v || undefined })}
      />
    </Row>
    {#if pie.holePct > 0}
      <Row label="Title in the hole">
        <Input
          class="cc-input-sm"
          aria-label="Doughnut title"
          value={pie.title ?? ""}
          onValueChange={(title) => set({ title: title || undefined })}
        />
      </Row>
    {/if}
  </section>

  <section class="cc-section">
    <span class="cc-section-title">Labels</span>
    <Row label="Slice labels">
      <Picker
        label="Label content"
        value={pie.labelContent}
        options={CONTENT}
        onChange={(v) => set({ labelContent: v as PieState["labelContent"] })}
      />
    </Row>
    <Row label="Categories">
      <Picker
        label="Category labels"
        value={pie.categories}
        options={CATEGORIES}
        onChange={(v) => set({ categories: v as PieState["categories"] })}
      />
    </Row>
    {#if pie.labelContent !== "percent"}
      <Row label="Prefix">
        <Input class="cc-input-sm" aria-label="Prefix" value={pie.unitPrefix ?? ""} onValueChange={(t) => set({ unitPrefix: t })} />
      </Row>
      <Row label="Suffix">
        <Input class="cc-input-sm" aria-label="Suffix" value={pie.unitSuffix ?? ""} onValueChange={(t) => set({ unitSuffix: t })} />
      </Row>
    {/if}
    <Row label="Decimals">
      <Picker
        label="Decimals"
        value={decimalsValue(pie.decimals)}
        options={DECIMALS}
        onChange={(v) => set({ decimals: v === "" ? undefined : Number(v) })}
      />
    </Row>
    {@render numberFormat?.()}
  </section>
</div>
