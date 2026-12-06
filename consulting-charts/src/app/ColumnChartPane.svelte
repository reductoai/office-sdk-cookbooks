<script lang="ts">
  import type { Snippet } from "svelte";
  import { Button } from "@ui-sdk/svelte/button";
  import { Input } from "@ui-sdk/svelte/input";
  import { Plus, Trash2 } from "lucide-svelte";
  import { layoutOf, legendOf, type StackedColumnState } from "../core/components/index.ts";
  import CheckRow from "./CheckRow.svelte";
  import Picker from "./Picker.svelte";
  import RangeRow from "./RangeRow.svelte";
  import Row from "./Row.svelte";
  import SeriesPane from "./SeriesPane.svelte";
  import { DECIMALS, decimalsValue } from "./decimals.ts";

  let {
    chart,
    part,
    onCommit,
    peers = 0,
    onSameScale,
    numberFormat,
  }: {
    chart: StackedColumnState;
    /** Design: how the chart is drawn. Annotations: what is drawn on top of the data. */
    part: "design" | "annotations";
    onCommit: (next: StackedColumnState) => void;
    /** Other column charts on the slide that the Scale button would align. */
    peers?: number;
    onSameScale?: () => void;
    /** The deck's number format rows, shown under Labels. */
    numberFormat?: Snippet;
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
  const WEIGHTS = [
    { value: "thin", label: "Thin" },
    { value: "wide", label: "Wide" },
  ];

  let chartLayout = $derived(layoutOf(chart));
  let isArea = $derived(Boolean(chart.area));
  let isBar = $derived(!isArea && chart.orientation === "bar");
  let layouts = $derived(isArea ? LAYOUTS.filter((l) => l.value !== "clustered") : LAYOUTS);
  let defaultLabels = $derived(chartLayout === "100%" ? "percent" : isArea ? "none" : "value");
  let defaultTotals = $derived(chartLayout === "stacked" && !isArea);
  let clustered = $derived(chartLayout === "clustered");
  let labels = $derived(chart.columns.map((c) => ({ value: c.label, label: c.label })));
  let names = $derived(chart.series.map((s) => ({ value: s.name, label: s.name })));
  let errorBars = $derived(chart.errorBars ?? []);
  let hasLines = $derived(chart.series.some((s) => s.type === "line"));
  let hasColumns = $derived(chart.series.some((s) => (s.type ?? "column") === "column"));
  let onSecondary = $derived(!isBar && chart.series.some((s) => s.type === "line" && s.axis === "secondary"));
  let seriesOptions = $derived([
    ...(hasColumns && !clustered ? [{ value: "", label: "Total" }] : []),
    ...chart.series
      .filter((s) => clustered || s.type === "line")
      .map((s) => ({ value: s.name, label: s.name })),
  ]);
  let defaultSeries = $derived(seriesOptions[0]?.value || undefined);
  let pickSeries = $derived(clustered || hasLines);
  const LEGEND_LABELS = {
    top: "Legend on top",
    bottom: "Legend below",
    right: "Legend on the right",
    series: "Series labels",
    none: "None",
  } as const;
  let legend = $derived(legendOf(chart));
  let legends = $derived(legend.offered.map((value) => ({ value, label: LEGEND_LABELS[value] })));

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
      legendPosition: area ? "series" : chart.legendPosition,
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
  const setBar = (idx: number, patch: Partial<{ from: string; to: string; weight: number | undefined }>) =>
    set({ errorBars: errorBars.map((b, i) => (i === idx ? { ...b, ...patch } : b)) });
</script>

<div class="cc-stack">
  {#if part === "design"}
    <section class="cc-section">
      <span class="cc-section-title">Chart</span>
      <Row label="Form">
        <Picker
          label="Orientation"
          value={isArea ? "area" : (chart.orientation ?? "column")}
          options={ORIENTATIONS}
          onChange={setForm}
        />
      </Row>
      <Row label="Type">
        <Picker label="Chart type" value={chartLayout} options={layouts} onChange={setLayout} />
      </Row>
      <Row label="Category order">
        <Picker
          label="Category order"
          value={chart.categoryOrder ?? "sheet"}
          options={CATEGORY_ORDERS}
          onChange={(v) => set({ categoryOrder: v as StackedColumnState["categoryOrder"] })}
        />
      </Row>
      <Row label={clustered ? "Bar order" : isArea ? "Area order" : "Segment order"}>
        <Picker
          label="Segment order"
          value={chart.segmentOrder ?? "sheet"}
          options={SEGMENT_ORDERS}
          onChange={(v) => set({ segmentOrder: v as StackedColumnState["segmentOrder"] })}
        />
      </Row>
    </section>

    <section class="cc-section">
      <span class="cc-section-title">Labels</span>
      <Row label="Labels">
        <Picker
          label="Segment labels"
          value={chart.segmentLabels ?? defaultLabels}
          options={clustered ? LABELS.filter((l) => l.value === "value" || l.value === "none") : LABELS}
          onChange={(v) => set({ segmentLabels: v as StackedColumnState["segmentLabels"] })}
        />
      </Row>
      <Row label="Legend">
        <Picker
          label="Legend"
          value={legend.at}
          options={legends}
          onChange={(v) => set({ legendPosition: v as StackedColumnState["legendPosition"] })}
        />
      </Row>
      {#if !clustered}
        <CheckRow
          label="Totals"
          checked={chart.showTotals ?? defaultTotals}
          onChange={(showTotals) => set({ showTotals })}
        />
      {/if}
      <Row label="Prefix">
        <Input class="cc-input-sm" aria-label="Prefix" value={chart.unitPrefix ?? ""} onValueChange={(text) => set({ unitPrefix: text })} />
      </Row>
      <Row label="Suffix">
        <Input class="cc-input-sm" aria-label="Suffix" value={chart.unitSuffix ?? ""} onValueChange={(text) => set({ unitSuffix: text })} />
      </Row>
      <Row label="Decimals">
        <Picker
          label="Decimals"
          value={decimalsValue(chart.decimals)}
          options={DECIMALS}
          onChange={(v) => set({ decimals: v === "" ? undefined : Number(v) })}
        />
      </Row>
      {@render numberFormat?.()}
    </section>

    <section class="cc-section">
      <span class="cc-section-title">Axes</span>
      {#if chartLayout !== "100%"}
        <CheckRow label="Gridlines" checked={Boolean(chart.gridlines)} onChange={(gridlines) => set({ gridlines })} />
        {#if !isBar}
          <CheckRow
            label="Axis on the right"
            checked={chart.axisSide === "end"}
            onChange={(on) => set({ axisSide: on ? "end" : undefined })}
          />
        {/if}
        <RangeRow
          label="Axis range"
          min={chart.axisMin}
          max={chart.axisMax}
          onChange={(axisMin, axisMax) => set({ axisMin, axisMax })}
        />
      {/if}
      {#if onSecondary}
        <RangeRow
          label="Secondary axis range"
          min={chart.secondaryAxisMin}
          max={chart.secondaryAxisMax}
          onChange={(secondaryAxisMin, secondaryAxisMax) => set({ secondaryAxisMin, secondaryAxisMax })}
        />
      {/if}
      <Row label="Axis title">
        <Input
          class="cc-input-sm"
          aria-label="Axis title"
          value={chart.axisTitle ?? ""}
          onValueChange={(text) => set({ axisTitle: text || undefined })}
        />
      </Row>
      {#if peers > 0}
        <Row label="Scale">
          <Button class="cc-mini-btn" onclick={() => onSameScale?.()}>Match the slide's other charts</Button>
        </Row>
      {/if}
    </section>

    <SeriesPane {chart} {set} />
  {:else}
    <section class="cc-section">
      <div class="cc-section-row">
        <span class="cc-section-title">CAGR arrows</span>
        <Button
          class="cc-mini-btn"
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
      {#if chart.cagrArrows.length === 0}
        <p class="cc-muted">Add an arrow to show the growth rate between two categories.</p>
      {/if}
      {#each chart.cagrArrows as arrow, idx (idx)}
        <Row label={"Arrow " + (idx + 1)}>
          <Picker
            label="CAGR start"
            value={arrow.from}
            options={labels}
            onChange={(from) => set({ cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, from } : a)) })}
          />
          <span class="cc-muted" aria-hidden="true">→</span>
          <Picker
            label="CAGR end"
            value={arrow.to}
            options={labels}
            onChange={(to) => set({ cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, to } : a)) })}
          />
          <Input
            class="cc-input-sm cc-input-years"
            aria-label="CAGR years"
            placeholder="auto"
            title="Years the arrow spans; auto counts them from the labels"
            value={arrow.years === undefined ? "" : String(arrow.years)}
            onValueChange={(text) => {
              const years = Number(text) > 0 ? Number(text) : undefined;
              set({ cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, years } : a)) });
            }}
          />
          <Button
            class="cc-del-btn"
            aria-label="Remove CAGR arrow"
            onclick={() => set({ cagrArrows: chart.cagrArrows.filter((_, i) => i !== idx) })}
          >
            <Trash2 />
          </Button>
        </Row>
        {#if pickSeries}
          <Row label="Series" sub>
            <Picker
              label="CAGR series"
              value={arrow.series ?? (clustered ? (chart.series[0]?.name ?? "") : "")}
              options={seriesOptions}
              onChange={(series) =>
                set({
                  cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, series: series || undefined } : a)),
                })}
            />
          </Row>
        {/if}
        {#if !clustered}
          <CheckRow
            label="Series CAGRs"
            sub
            checked={Boolean(arrow.seriesLabels)}
            onChange={(seriesLabels) =>
              set({ cagrArrows: chart.cagrArrows.map((a, i) => (i === idx ? { ...a, seriesLabels } : a)) })}
          />
        {/if}
      {/each}
    </section>

    <section class="cc-section">
      <div class="cc-section-row">
        <span class="cc-section-title">Difference arrows</span>
        <Button
          class="cc-mini-btn"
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
      {#if chart.diffArrows.length === 0}
        <p class="cc-muted">Add an arrow to compare two categories.</p>
      {/if}
      {#each chart.diffArrows as arrow, idx (idx)}
        <Row label={"Arrow " + (idx + 1)}>
          <Picker
            label="Difference start"
            value={arrow.from}
            options={labels}
            onChange={(from) => set({ diffArrows: chart.diffArrows.map((a, i) => (i === idx ? { ...a, from } : a)) })}
          />
          <span class="cc-muted" aria-hidden="true">→</span>
          <Picker
            label="Difference end"
            value={arrow.to}
            options={labels}
            onChange={(to) => set({ diffArrows: chart.diffArrows.map((a, i) => (i === idx ? { ...a, to } : a)) })}
          />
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
            class="cc-del-btn"
            aria-label="Remove difference arrow"
            onclick={() => set({ diffArrows: chart.diffArrows.filter((_, i) => i !== idx) })}
          >
            <Trash2 />
          </Button>
        </Row>
        {#if pickSeries}
          <Row label="Series" sub>
            <Picker
              label="Difference series"
              value={arrow.series ?? (clustered ? (chart.series[0]?.name ?? "") : "")}
              options={seriesOptions}
              onChange={(series) =>
                set({
                  diffArrows: chart.diffArrows.map((a, i) => (i === idx ? { ...a, series: series || undefined } : a)),
                })}
            />
          </Row>
        {/if}
      {/each}
    </section>

    <section class="cc-section">
      <div class="cc-section-row">
        <span class="cc-section-title">Value lines</span>
        {#if !chart.valueLine}
          <Button class="cc-mini-btn" onclick={() => set({ valueLine: { value: 0 } })}>
            <Plus /> Line
          </Button>
        {/if}
      </div>
      {#if chart.valueLine}
        {@const line = chart.valueLine}
        <Row label="Line at">
          <Input
            class="cc-input-sm"
            aria-label="Value line value"
            inputmode="decimal"
            value={String(line.value)}
            onValueChange={(text) => {
              const value = Number(text);
              if (text.trim() !== "" && Number.isFinite(value)) set({ valueLine: { ...line, value } });
            }}
          />
          <Input
            class="cc-input-sm"
            aria-label="Value line label"
            placeholder="Label"
            value={line.label ?? ""}
            onValueChange={(text) => set({ valueLine: { ...line, label: text || undefined } })}
          />
          <Button class="cc-del-btn" aria-label="Remove value line" onclick={() => set({ valueLine: null })}>
            <Trash2 />
          </Button>
        </Row>
      {/if}
    </section>

    <section class="cc-section">
      <div class="cc-section-row">
        <span class="cc-section-title">Error bars</span>
        <Button
          class="cc-mini-btn"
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
        <Row label={"Bar " + (idx + 1)}>
          <Picker label="Error bar from" value={bar.from} options={names} onChange={(from) => setBar(idx, { from })} />
          <span class="cc-muted" aria-hidden="true">↔</span>
          <Picker label="Error bar to" value={bar.to} options={names} onChange={(to) => setBar(idx, { to })} />
          <Picker
            label="Error bar width"
            compact
            value={(bar.weight ?? 0) >= 4 ? "wide" : "thin"}
            options={WEIGHTS}
            onChange={(w) => setBar(idx, { weight: w === "wide" ? 16 : undefined })}
          />
          <Button
            class="cc-del-btn"
            aria-label="Remove error bar"
            onclick={() => set({ errorBars: errorBars.filter((_, i) => i !== idx) })}
          >
            <Trash2 />
          </Button>
        </Row>
      {/each}
    </section>

    {#if !clustered && !isArea}
      <section class="cc-section">
        <span class="cc-section-title">Connectors</span>
        <CheckRow
          label="Series connectors"
          checked={Boolean(chart.showConnectors)}
          onChange={(showConnectors) => set({ showConnectors })}
        />
      </section>
    {/if}
  {/if}
</div>
