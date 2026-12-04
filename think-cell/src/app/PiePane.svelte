<script lang="ts">
  import { Input } from "@ui-sdk/svelte/input";
  import type { PieOrder, PieState } from "../core/components/index.ts";
  import Picker from "./Picker.svelte";

  let { pie, onCommit }: { pie: PieState; onCommit: (next: PieState) => void } = $props();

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

<div class="tc-stack">
  <section class="tc-section">
    <span class="tc-section-title">Pie / Doughnut</span>
    <div class="tc-inline-fields">
      <label>
        <span>Type</span>
        <Picker
          label="Pie type"
          value={String(pie.holePct)}
          options={holeOptions}
          onChange={(v) => set({ holePct: Number(v) })}
        />
      </label>
      <label>
        <span>Start angle</span>
        <Picker
          label="Start angle"
          value={String(pie.rotation)}
          options={rotationOptions}
          onChange={(v) => set({ rotation: Number(v) })}
        />
      </label>
    </div>
    <div class="tc-inline-fields is-single">
      <label>
        <span>Slice order</span>
        <Picker label="Slice order" value={pie.order} options={ORDERS} onChange={(v) => set({ order: v as PieOrder })} />
      </label>
    </div>
    <div class="tc-inline-fields is-single">
      <label>
        <span>Pull out slice</span>
        <Picker
          label="Pull out slice"
          value={pie.slices.some((s) => s.label === pie.pulled) ? pie.pulled! : ""}
          options={pullOptions}
          onChange={(v) => set({ pulled: v || undefined })}
        />
      </label>
    </div>
    {#if pie.holePct > 0}
      <div class="tc-inline-fields is-single">
        <label>
          <span>Title in the hole</span>
          <Input
            class="tc-input-sm"
            aria-label="Doughnut title"
            value={pie.title ?? ""}
            onValueChange={(title) => set({ title: title || undefined })}
          />
        </label>
      </div>
    {/if}
  </section>

  <section class="tc-section">
    <span class="tc-section-title">Labels</span>
    <div class="tc-inline-fields">
      <label>
        <span>Slice labels</span>
        <Picker
          label="Label content"
          value={pie.labelContent}
          options={CONTENT}
          onChange={(v) => set({ labelContent: v as PieState["labelContent"] })}
        />
      </label>
      <label>
        <span>Categories</span>
        <Picker
          label="Category labels"
          value={pie.categories}
          options={CATEGORIES}
          onChange={(v) => set({ categories: v as PieState["categories"] })}
        />
      </label>
    </div>
    {#if pie.labelContent !== "percent"}
      <div class="tc-inline-fields">
        <label>
          <span>Prefix</span>
          <Input class="tc-input-sm" value={pie.unitPrefix ?? ""} onValueChange={(t) => set({ unitPrefix: t })} />
        </label>
        <label>
          <span>Suffix</span>
          <Input class="tc-input-sm" value={pie.unitSuffix ?? ""} onValueChange={(t) => set({ unitSuffix: t })} />
        </label>
      </div>
    {/if}
  </section>
</div>
