<script lang="ts">
  import { Button } from "@ui-sdk/svelte/button";
  import { Checkbox, CheckboxIndicator } from "@ui-sdk/svelte/checkbox";
  import { Check, ChartLine, Plus, Trash2 } from "lucide-svelte";
  import type { SeriesSpec, StackedColumnState } from "../core/components/index.ts";
  import Picker from "./Picker.svelte";

  let { chart, set }: { chart: StackedColumnState; set: (patch: Partial<StackedColumnState>) => void } = $props();

  const TYPES = [
    { value: "column", label: "Columns" },
    { value: "line", label: "Line" },
    { value: "net", label: "Net line" },
    { value: "table", label: "Data table row" },
  ];
  const NET_JOINS = [
    { value: "none", label: "Separate" },
    { value: "connectors", label: "Connectors" },
    { value: "step", label: "Step line" },
  ];
  const AXES = [
    { value: "primary", label: "Primary axis" },
    { value: "secondary", label: "Secondary axis" },
  ];
  const MARKERS = [
    { value: "none", label: "No marker" },
    { value: "circle", label: "Circle" },
    { value: "square", label: "Square" },
    { value: "diamond", label: "Diamond" },
    { value: "triangle", label: "Triangle" },
  ];
  const LINES = [
    { value: "solid", label: "Solid" },
    { value: "dash", label: "Dashed" },
    { value: "none", label: "No line" },
  ];
  const POINT_LABELS = [
    { value: "none", label: "No labels" },
    { value: "all", label: "All points" },
    { value: "last", label: "Last point" },
  ];

  let names = $derived(chart.series.map((s) => ({ value: s.name, label: s.name })));
  let isBar = $derived(!chart.area && chart.orientation === "bar");
  let types = $derived(chart.area ? [{ value: "column", label: "Area" }, TYPES[1]!] : TYPES);
  let errorBars = $derived(chart.errorBars ?? []);

  const setSeries = (idx: number, patch: Partial<SeriesSpec>) =>
    set({ series: chart.series.map((s, i) => (i === idx ? { ...s, ...patch } : s)) });
  const setBar = (idx: number, patch: Partial<{ from: string; to: string }>) =>
    set({ errorBars: errorBars.map((b, i) => (i === idx ? { ...b, ...patch } : b)) });
</script>

<section class="tc-section">
  <span class="tc-section-title"><ChartLine /> Series</span>
  {#each chart.series as ser, idx (idx)}
    <div class="tc-series-row">
      <span class="tc-swatch" style:background={ser.color}></span>
      <span class="tc-series-name" title={ser.name}>{ser.name}</span>
      <Picker
        label={"Series type " + ser.name}
        value={ser.type ?? "column"}
        options={types}
        onChange={(v) => setSeries(idx, { type: v as SeriesSpec["type"] })}
      />
    </div>
    {#if ser.type === "net"}
      <div class="tc-inline-fields tc-series-detail">
        <label>
          <span>Join</span>
          <Picker
            label={"Net line join " + ser.name}
            value={ser.netJoin ?? "none"}
            options={NET_JOINS}
            onChange={(v) => setSeries(idx, { netJoin: v as SeriesSpec["netJoin"] })}
          />
        </label>
        <label>
          <span>Line</span>
          <Picker
            label={"Line " + ser.name}
            value={ser.lineStyle ?? "dash"}
            options={LINES.slice(0, 2)}
            onChange={(v) => setSeries(idx, { lineStyle: v as SeriesSpec["lineStyle"] })}
          />
        </label>
      </div>
    {/if}
    {#if ser.type === "line"}
      <div class="tc-inline-fields tc-series-detail">
        {#if !isBar}
          <label>
            <span>Axis</span>
            <Picker
              label={"Axis " + ser.name}
              value={ser.axis ?? "primary"}
              options={AXES}
              onChange={(v) => setSeries(idx, { axis: v as SeriesSpec["axis"] })}
            />
          </label>
        {/if}
        <label>
          <span>Line</span>
          <Picker
            label={"Line " + ser.name}
            value={ser.lineStyle ?? "solid"}
            options={LINES}
            onChange={(v) => setSeries(idx, { lineStyle: v as SeriesSpec["lineStyle"] })}
          />
        </label>
        <label>
          <span>Marker</span>
          <Picker
            label={"Marker " + ser.name}
            value={ser.marker ?? "none"}
            options={MARKERS}
            onChange={(v) => setSeries(idx, { marker: v as SeriesSpec["marker"] })}
          />
        </label>
        <label>
          <span>Labels</span>
          <Picker
            label={"Point labels " + ser.name}
            value={ser.labels ?? "none"}
            options={POINT_LABELS}
            onChange={(v) => setSeries(idx, { labels: v as SeriesSpec["labels"] })}
          />
        </label>
      </div>
      {#if !isBar}
        <label class="tc-check tc-series-detail">
          <Checkbox
            class="checkbox"
            checked={Boolean(ser.smooth)}
            onCheckedChange={(checked) => setSeries(idx, { smooth: checked === true })}
          >
            <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
          </Checkbox>
          <span>Smooth line</span>
        </label>
      {/if}
    {/if}
  {/each}
</section>

<section class="tc-section">
  <div class="tc-section-row">
    <span class="tc-section-title">Error Bars</span>
    <Button
      class="tc-mini-btn"
      disabled={chart.series.length < 2}
      onclick={() =>
        set({
          errorBars: [...errorBars, { from: chart.series[0]!.name, to: chart.series[1]!.name }],
        })}
    >
      <Plus /> Error bar
    </Button>
  </div>
  {#each errorBars as bar, idx (idx)}
    <div class="tc-arrow-row">
      <Picker label="Error bar from" value={bar.from} options={names} onChange={(from) => setBar(idx, { from })} />
      <span class="tc-muted">↔</span>
      <Picker label="Error bar to" value={bar.to} options={names} onChange={(to) => setBar(idx, { to })} />
      <label class="tc-check">
        <Checkbox
          class="checkbox"
          checked={(bar.weight ?? 0) >= 4}
          onCheckedChange={(checked) =>
            set({
              errorBars: errorBars.map((b, i) => (i === idx ? { ...b, weight: checked === true ? 16 : undefined } : b)),
            })}
        >
          <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
        </Checkbox>
        <span>Wide</span>
      </label>
      <Button
        class="tc-del-btn"
        aria-label="Remove error bar"
        onclick={() => set({ errorBars: errorBars.filter((_, i) => i !== idx) })}
      >
        <Trash2 />
      </Button>
    </div>
  {/each}
</section>
