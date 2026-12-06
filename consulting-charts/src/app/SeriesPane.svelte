<script lang="ts">
  import type { SeriesSpec, StackedColumnState } from "../core/components/index.ts";
  import CheckRow from "./CheckRow.svelte";
  import Picker from "./Picker.svelte";
  import Row from "./Row.svelte";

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

  let isBar = $derived(!chart.area && chart.orientation === "bar");
  // Bar charts draw no data table rows (columnData), so they are not offered there.
  let types = $derived(
    chart.area ? [{ value: "column", label: "Area" }, TYPES[1]!] : isBar ? TYPES.filter((t) => t.value !== "table") : TYPES,
  );

  const setSeries = (idx: number, patch: Partial<SeriesSpec>) =>
    set({ series: chart.series.map((s, i) => (i === idx ? { ...s, ...patch } : s)) });
</script>

<section class="cc-section">
  <span class="cc-section-title">Series</span>
  {#each chart.series as ser, idx (idx)}
    <Row label={ser.name} swatch={ser.color} wide>
      <Picker
        label={"Series type " + ser.name}
        value={ser.type ?? "column"}
        options={types}
        onChange={(v) => setSeries(idx, { type: v as SeriesSpec["type"] })}
      />
    </Row>
    {#if ser.type === "net"}
      <Row label="Join" sub>
        <Picker
          label={"Net line join " + ser.name}
          value={ser.netJoin ?? "none"}
          options={NET_JOINS}
          onChange={(v) => setSeries(idx, { netJoin: v as SeriesSpec["netJoin"] })}
        />
      </Row>
      <Row label="Line" sub>
        <Picker
          label={"Line " + ser.name}
          value={ser.lineStyle ?? "dash"}
          options={LINES.slice(0, 2)}
          onChange={(v) => setSeries(idx, { lineStyle: v as SeriesSpec["lineStyle"] })}
        />
      </Row>
    {/if}
    {#if ser.type === "line"}
      {#if !isBar}
        <Row label="Axis" sub>
          <Picker
            label={"Axis " + ser.name}
            value={ser.axis ?? "primary"}
            options={AXES}
            onChange={(v) => setSeries(idx, { axis: v as SeriesSpec["axis"] })}
          />
        </Row>
      {/if}
      <Row label="Line" sub>
        <Picker
          label={"Line " + ser.name}
          value={ser.lineStyle ?? "solid"}
          options={LINES}
          onChange={(v) => setSeries(idx, { lineStyle: v as SeriesSpec["lineStyle"] })}
        />
      </Row>
      <Row label="Marker" sub>
        <Picker
          label={"Marker " + ser.name}
          value={ser.marker ?? "none"}
          options={MARKERS}
          onChange={(v) => setSeries(idx, { marker: v as SeriesSpec["marker"] })}
        />
      </Row>
      <Row label="Point labels" sub>
        <Picker
          label={"Point labels " + ser.name}
          value={ser.labels ?? "none"}
          options={POINT_LABELS}
          onChange={(v) => setSeries(idx, { labels: v as SeriesSpec["labels"] })}
        />
      </Row>
      {#if !isBar}
        <CheckRow label="Smooth line" sub checked={Boolean(ser.smooth)} onChange={(smooth) => setSeries(idx, { smooth })} />
      {/if}
    {/if}
  {/each}
  {#if chart.series.some((s) => s.type === "line")}
    <CheckRow
      label="Interpolate blanks"
      checked={Boolean(chart.interpolate)}
      onChange={(interpolate) => set({ interpolate })}
    />
  {/if}
</section>
