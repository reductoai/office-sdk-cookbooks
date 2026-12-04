<script lang="ts">
  import { Button } from "@ui-sdk/svelte/button";
  import { Checkbox, CheckboxIndicator } from "@ui-sdk/svelte/checkbox";
  import { Input } from "@ui-sdk/svelte/input";
  import { ArrowUpDown, Check, Plus, TrendingUp, Trash2 } from "lucide-svelte";
  import { layoutOf, type StackedColumnState } from "../core/components/index.ts";
  import Picker from "./Picker.svelte";
  import SeriesPane from "./SeriesPane.svelte";

  let {
    chart,
    onCommit,
    peers = 0,
    onSameScale,
  }: {
    chart: StackedColumnState;
    onCommit: (next: StackedColumnState) => void;
    /** Other column charts on the slide that Same Scale would align. */
    peers?: number;
    onSameScale?: () => void;
  } = $props();

  const ORIENTATIONS = [
    { value: "column", label: "Column" },
    { value: "bar", label: "Bar" },
    { value: "area", label: "Area" },
  ];
  const LAYOUTS = [
    { value: "stacked", label: "Stacked" },
    { value: "100%", label: "100% stacked" },
    { value: "clustered", label: "Clustered" },
  ];
  const SEGMENT_ORDERS = [
    { value: "sheet", label: "Sheet order" },
    { value: "reverse", label: "Reverse sheet order" },
  ];
  const CATEGORY_ORDERS = [
    { value: "sheet", label: "Sheet order" },
    { value: "reverse", label: "Reverse sheet order" },
    { value: "descending", label: "Largest first" },
    { value: "ascending", label: "Smallest first" },
  ];
  const LABELS = [
    { value: "value", label: "Values" },
    { value: "percent", label: "Percentages" },
    { value: "both", label: "Values and %" },
    { value: "none", label: "None" },
  ];
  const MODES = [
    { value: "percent", label: "%" },
    { value: "delta", label: "Δ" },
  ];

  let chartLayout = $derived(layoutOf(chart));
  let isArea = $derived(Boolean(chart.area));
  let isBar = $derived(!isArea && chart.orientation === "bar");
  let layouts = $derived(isArea ? LAYOUTS.filter((l) => l.value !== "clustered") : LAYOUTS);
  let defaultLabels = $derived(chartLayout === "100%" ? "percent" : isArea ? "none" : "value");
  let defaultTotals = $derived(chartLayout === "stacked" && !isArea);
  let clustered = $derived(chartLayout === "clustered");
  let labels = $derived(chart.columns.map((c) => ({ value: c.label, label: c.label })));
  let hasLines = $derived(chart.series.some((s) => s.type === "line"));
  let hasColumns = $derived(chart.series.some((s) => (s.type ?? "column") === "column"));
  let seriesOptions = $derived([
    ...(hasColumns && !clustered ? [{ value: "", label: "Total" }] : []),
    ...chart.series
      .filter((s) => clustered || s.type === "line")
      .map((s) => ({ value: s.name, label: s.name })),
  ]);
  let defaultSeries = $derived(seriesOptions[0]?.value || undefined);
  let pickSeries = $derived(clustered || hasLines);
  let legends = $derived([
    { value: "top", label: "Legend on top" },
    { value: "bottom", label: "Legend below" },
    ...((isBar || clustered) && !hasLines ? [] : [{ value: "series", label: "Series labels" }]),
    { value: "none", label: "None" },
  ]);

  const set = (patch: Partial<StackedColumnState>) => onCommit({ ...chart, ...patch });

  function setForm(v: string) {
    const area = v === "area";
    const layout = area && chartLayout === "clustered" ? "stacked" : chartLayout;
    set({
      area: area || undefined,
      orientation: area ? "column" : (v as StackedColumnState["orientation"]),
      layout,
      showTotals: area ? false : layout === "stacked",
      segmentLabels: layout === "100%" ? "percent" : area ? "none" : "value",
      showConnectors: area ? false : chart.showConnectors,
      legendPosition: area ? "series" : v === "bar" && chart.legendPosition === "series" ? "top" : chart.legendPosition,
    });
  }

  function setLayout(next: string) {
    set({
      layout: next as StackedColumnState["layout"],
      normalized100: undefined,
      showTotals: next === "stacked" && !isArea,
      segmentLabels: next === "100%" ? "percent" : isArea ? "none" : "value",
      legendPosition: next === "clustered" && chart.legendPosition === "series" ? "top" : chart.legendPosition,
    });
  }

  const first = () => chart.columns[0]?.label ?? "";
  const last = () => chart.columns[chart.columns.length - 1]?.label ?? "";
</script>

<div class="tc-stack">
  <section class="tc-section">
    <span class="tc-section-title">Chart</span>
    <div class="tc-inline-fields">
      <label>
        <span>Form</span>
        <Picker
          label="Orientation"
          value={isArea ? "area" : (chart.orientation ?? "column")}
          options={ORIENTATIONS}
          onChange={setForm}
        />
      </label>
      <label>
        <span>Type</span>
        <Picker label="Chart type" value={chartLayout} options={layouts} onChange={setLayout} />
      </label>
      <label>
        <span>Categories</span>
        <Picker
          label="Category order"
          value={chart.categoryOrder ?? "sheet"}
          options={CATEGORY_ORDERS}
          onChange={(v) => set({ categoryOrder: v as StackedColumnState["categoryOrder"] })}
        />
      </label>
      <label>
        <span>{clustered ? "Bars" : isArea ? "Areas" : "Segments"}</span>
        <Picker
          label="Segment order"
          value={chart.segmentOrder ?? "sheet"}
          options={SEGMENT_ORDERS}
          onChange={(v) => set({ segmentOrder: v as StackedColumnState["segmentOrder"] })}
        />
      </label>
      <label>
        <span>Labels</span>
        <Picker
          label="Segment labels"
          value={chart.segmentLabels ?? defaultLabels}
          options={clustered ? LABELS.filter((l) => l.value === "value" || l.value === "none") : LABELS}
          onChange={(v) => set({ segmentLabels: v as StackedColumnState["segmentLabels"] })}
        />
      </label>
      <label>
        <span>Legend</span>
        <Picker
          label="Legend"
          value={chart.legendPosition ?? "top"}
          options={legends}
          onChange={(v) => set({ legendPosition: v as StackedColumnState["legendPosition"] })}
        />
      </label>
    </div>
    {#if !clustered}
      <div class="tc-arrow-row">
        <label class="tc-check">
          <Checkbox
            class="checkbox"
            checked={chart.showTotals ?? defaultTotals}
            onCheckedChange={(checked) => set({ showTotals: checked === true })}
          >
            <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
          </Checkbox>
          <span>Totals</span>
        </label>
        {#if !isArea}
          <label class="tc-check">
            <Checkbox
              class="checkbox"
              checked={Boolean(chart.showConnectors)}
              onCheckedChange={(checked) => set({ showConnectors: checked === true })}
            >
              <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
            </Checkbox>
            <span>Series connectors</span>
          </label>
        {/if}
      </div>
    {/if}
    {#if chartLayout !== "100%"}
      <label class="tc-check">
        <Checkbox
          class="checkbox"
          checked={Boolean(chart.gridlines)}
          onCheckedChange={(checked) => set({ gridlines: checked === true })}
        >
          <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
        </Checkbox>
        <span>Gridlines</span>
      </label>
      {#if !isBar}
        <label class="tc-check">
          <Checkbox
            class="checkbox"
            checked={chart.axisSide === "end"}
            onCheckedChange={(checked) => set({ axisSide: checked === true ? "end" : undefined })}
          >
            <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
          </Checkbox>
          <span>Axis labels on the right</span>
        </label>
      {/if}
    {/if}
    {#if chart.series.some((s) => s.type === "line")}
      <label class="tc-check">
        <Checkbox
          class="checkbox"
          checked={Boolean(chart.interpolate)}
          onCheckedChange={(checked) => set({ interpolate: checked === true })}
        >
          <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
        </Checkbox>
        <span>Interpolate blanks</span>
      </label>
    {/if}
    {#if peers > 0 || chart.axisMax !== undefined}
      <div class="tc-section-row">
        {#if peers > 0}
          <Button class="tc-mini-btn" onclick={() => onSameScale?.()}>Same scale</Button>
        {/if}
        {#if chart.axisMax !== undefined}
          <Button class="tc-mini-btn" onclick={() => set({ axisMax: undefined })}>Independent scale</Button>
        {/if}
      </div>
    {/if}
  </section>

  <SeriesPane {chart} {set} />

  <section class="tc-section">
    <div class="tc-section-row">
      <span class="tc-section-title"><TrendingUp /> CAGR Arrows</span>
      <Button
        class="tc-mini-btn"
        onclick={() =>
          set({
            cagrArrows: [
              ...chart.cagrArrows,
              { from: first(), to: last(), caption: "CAGR", series: defaultSeries },
            ],
          })}
      >
        <Plus /> Arrow
      </Button>
    </div>
    {#each chart.cagrArrows as arrow, idx (idx)}
      <div class="tc-arrow-row">
        <Picker
          label="CAGR start"
          value={arrow.from}
          options={labels}
          onChange={(from) => set({ cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, from } : a)) })}
        />
        <span class="tc-muted">→</span>
        <Picker
          label="CAGR end"
          value={arrow.to}
          options={labels}
          onChange={(to) => set({ cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, to } : a)) })}
        />
        {#if pickSeries}
          <Picker
            label="CAGR series"
            value={arrow.series ?? (clustered ? (chart.series[0]?.name ?? "") : "")}
            options={seriesOptions}
            onChange={(series) =>
              set({
                cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, series: series || undefined } : a)),
              })}
          />
        {/if}
        <Button
          class="tc-del-btn"
          aria-label="Remove CAGR arrow"
          onclick={() => set({ cagrArrows: chart.cagrArrows.filter((_, i) => i !== idx) })}
        >
          <Trash2 />
        </Button>
      </div>
      {#if !clustered}
        <label class="tc-check">
          <Checkbox
            class="checkbox"
            checked={Boolean(arrow.seriesLabels)}
            onCheckedChange={(checked) =>
              set({
                cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, seriesLabels: checked === true } : a)),
              })}
          >
            <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
          </Checkbox>
          <span>Series CAGRs</span>
        </label>
      {/if}
    {/each}
  </section>

  <section class="tc-section">
    <div class="tc-section-row">
      <span class="tc-section-title"><ArrowUpDown /> Difference Arrows</span>
      <Button
        class="tc-mini-btn"
        onclick={() =>
          set({
            diffArrows: [
              ...chart.diffArrows,
              {
                from: chart.columns[chart.columns.length - 2]?.label ?? first(),
                to: last(),
                mode: "percent",
                series: defaultSeries,
              },
            ],
          })}
      >
        <Plus /> Arrow
      </Button>
    </div>
    {#each chart.diffArrows as arrow, idx (idx)}
      <div class="tc-arrow-row">
        <Picker
          label="Difference start"
          value={arrow.from}
          options={labels}
          onChange={(from) => set({ diffArrows: chart.diffArrows.map((a, i) => (i === idx ? { ...a, from } : a)) })}
        />
        <span class="tc-muted">→</span>
        <Picker
          label="Difference end"
          value={arrow.to}
          options={labels}
          onChange={(to) => set({ diffArrows: chart.diffArrows.map((a, i) => (i === idx ? { ...a, to } : a)) })}
        />
        {#if pickSeries}
          <Picker
            label="Difference series"
            value={arrow.series ?? (clustered ? (chart.series[0]?.name ?? "") : "")}
            options={seriesOptions}
            onChange={(series) =>
              set({
                diffArrows: chart.diffArrows.map((a, i) => (i === idx ? { ...a, series: series || undefined } : a)),
              })}
          />
        {/if}
        <Picker
          label="Difference label"
          compact
          value={arrow.mode}
          options={MODES}
          onChange={(mode) =>
            set({
              diffArrows: chart.diffArrows.map((a, i) =>
                i === idx ? { ...a, mode: mode as "percent" | "delta" } : a,
              ),
            })}
        />
        <Button
          class="tc-del-btn"
          aria-label="Remove difference arrow"
          onclick={() => set({ diffArrows: chart.diffArrows.filter((_, i) => i !== idx) })}
        >
          <Trash2 />
        </Button>
      </div>
    {/each}
  </section>

  <section class="tc-section">
    <span class="tc-section-title">Units</span>
    <div class="tc-inline-fields">
      <label>
        <span>Prefix</span>
        <Input class="tc-input-sm" value={chart.unitPrefix ?? ""} onValueChange={(text) => set({ unitPrefix: text })} />
      </label>
      <label>
        <span>Suffix</span>
        <Input class="tc-input-sm" value={chart.unitSuffix ?? ""} onValueChange={(text) => set({ unitSuffix: text })} />
      </label>
      <label>
        <span>Axis title</span>
        <Input
          class="tc-input-sm"
          value={chart.axisTitle ?? ""}
          onValueChange={(text) => set({ axisTitle: text || undefined })}
        />
      </label>
    </div>
  </section>
</div>
