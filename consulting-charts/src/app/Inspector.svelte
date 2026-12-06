<script lang="ts">
  import { Button } from "@ui-sdk/svelte/button";
  import { Input } from "@ui-sdk/svelte/input";
  import { Tabs, TabsList, TabsPanel, TabsTab } from "@ui-sdk/svelte/tabs";
  import type { Snippet } from "svelte";
  import type { ComponentInfo } from "@reductoai/pptx/editor";
  import { Plus, SlidersHorizontal, Trash2 } from "lucide-svelte";
  import type { EditorView } from "@reductoai/pptx/editor";
  import type { PptxEditorModel } from "@reductoai/pptx-editor";
  import {
    PALETTES,
    type AgendaState,
    type AgendaStyle,
    type LogoWallState,
    type ProcessFlowState,
    type PieState,
    type SymbolState,
    type ConnectorState,
    type CellKind,
    type TableCellKind,
    cellKey,
    resolveKind,
    type TableState,
    type BubbleMatrixState,
    type DiffArrow,
    type GanttState,
    type MekkoState,
    type NumberStyle,
    type PaletteKey,
    type SankeyState,
    type StackedColumnState,
    type TornadoState,
    type WaterfallState,
    chartTitle,
    sameScale,
  } from "../core/components/index.ts";
  import { DEFAULT_FONT_SIZE } from "../core/components/shared.ts";
  import ColumnChartPane from "./ColumnChartPane.svelte";
  import PiePane from "./PiePane.svelte";
  import ProcessFlowPane from "./ProcessFlowPane.svelte";
  import SymbolPane from "./SymbolPane.svelte";
  import ConnectorPane from "./ConnectorPane.svelte";
  import CheckRow from "./CheckRow.svelte";
  import InsertMenu from "./InsertMenu.svelte";
  import NumberFormatRows from "./NumberFormatRows.svelte";
  import Picker from "./Picker.svelte";
  import RangeRow from "./RangeRow.svelte";
  import Row from "./Row.svelte";
  import { DECIMALS, decimalsValue } from "./decimals.ts";

  const MODES = [
    { value: "percent", label: "%" },
    { value: "delta", label: "Δ" },
  ];

  const CELL_KINDS: { value: TableCellKind; label: string }[] = [
    { value: "text", label: "Text" },
    { value: "number", label: "Number" },
    { value: "harvey", label: "Harvey ball" },
    { value: "check", label: "Checkbox" },
    { value: "bar", label: "Bar" },
    { value: "bullets", label: "Bullets" },
    { value: "rating", label: "Rating arrow" },
    { value: "tick", label: "Tick" },
    { value: "logos", label: "Logos" },
    { value: "auto", label: "Auto (per cell)" },
  ];
  const ROW_HEADERS = [
    { value: "plain", label: "Plain" },
    { value: "block", label: "Block" },
    { value: "tint", label: "Tint" },
  ];
  const HEADERS = [
    { value: "rule", label: "Rule" },
    { value: "bar", label: "Bar" },
    { value: "chevron", label: "Chevrons" },
  ];
  const RULES = [
    { value: "solid", label: "Solid" },
    { value: "dashed", label: "Dashed" },
    { value: "none", label: "None" },
  ];
  const COLUMN_DEFAULT = "__column__";
  /** Charts with no text-size setting of their own. */
  const UNSIZED = new Set(["reducto.sankey", "reducto.symbol", "reducto.connector"]);
  const TEXT_SIZES = [8, 10, 12, 14, 16, 18, 20, 24];
  const FIT = "fit";
  /** The text-size choices: the usual sizes, the chart's own when it is another, and "fit" where a chart can. */
  function textSizes(type: string, current: number | typeof FIT) {
    const sizes = [...new Set([...TEXT_SIZES, ...(current === FIT ? [] : [current])])].sort((a, b) => a - b);
    return [
      ...(type === "reducto.table" ? [{ value: FIT, label: "Fit to frame" }] : []),
      ...sizes.map((s) => ({ value: String(s), label: `${s} pt` })),
    ];
  }
  const CHAPTER_LEVELS = [
    { value: "1", label: "Chapters" },
    { value: "2", label: "Chapters and subchapters" },
    { value: "3", label: "All levels" },
  ];

  let cellRow = $state("");
  let cellCol = $state("");
  let slideLevels = $state("1");

  /** The override picker's cell; it falls back to the first row and column when one is gone. */
  /** Whether any cell of the table draws a rating arrow. */
  const hasRating = (tbl: TableState) =>
    tbl.rows.some((r, ri) => r.some((_, ci) => ci > 0 && resolveKind(tbl, ri, ci) === "rating"));

  function cellPick(tbl: TableState) {
    const rows = tbl.rows.map((r) => String(r[0] ?? ""));
    const cols = tbl.columns.slice(1).map((c) => c.header);
    const row = rows.includes(cellRow) ? cellRow : (rows[0] ?? "");
    const col = cols.includes(cellCol) ? cellCol : (cols[0] ?? "");
    return { rows, cols, row, col, key: cellKey(row, col) };
  }

  function setCellKind(tbl: TableState, key: string, kind: string) {
    const { [key]: _, ...rest } = tbl.cellKinds ?? {};
    const cellKinds = kind === COLUMN_DEFAULT ? rest : { ...rest, [key]: kind as CellKind };
    return { ...tbl, cellKinds };
  }
  const TOC = "__toc__";

  const optionsOf = (labels: string[]) => labels.map((label) => ({ value: label, label }));

  let {
    selected,
    onSlide,
    onPick,
    onCommit,
    onChapterSlides,
    datasheet,
    model,
    view,
    onNumberFormat,
  }: {
    model: PptxEditorModel | null;
    view: EditorView | null;
    /** Sets how every chart in the deck prints numbers. */
    onNumberFormat: (style: NumberStyle) => void;
    selected: ComponentInfo | null;
    onSlide: ComponentInfo[];
    onPick: (c: ComponentInfo) => void;
    onCommit: (key: string, next: unknown) => void;
    onChapterSlides: (source: ComponentInfo, levels: number) => void;
    datasheet?: Snippet;
  } = $props();

  const TITLES: Record<string, string> = {
    "reducto.stackedColumn": "Stacked column",
    "reducto.waterfall": "Waterfall",
    "reducto.mekko": "Marimekko",
    "reducto.gantt": "Gantt",
    "reducto.tornado": "Tornado",
    "reducto.bubble": "Bubble",
    "reducto.sankey": "Sankey",
    "reducto.table": "Table",
    "reducto.agenda": "Agenda",
    "reducto.logo-wall": "Logo wall",
    "reducto.processFlow": "Process flow",
    "reducto.pie": "Pie",
    "reducto.connector": "Connector",
  };
  /** Kinds with something to draw on top of the data: arrows, value lines, error bars, series connectors. */
  const ANNOTATED = new Set(["reducto.stackedColumn", "reducto.waterfall"]);
  /** Kinds whose palette button recolours something. */
  const UNPAINTED = new Set(["reducto.sankey", "reducto.connector"]);
  /** Kinds that print no numbers or dates, so the deck's number format is not offered there. */
  const NUMBERLESS = new Set(["reducto.symbol", "reducto.connector", "reducto.agenda", "reducto.processFlow", "reducto.logo-wall"]);
  const WALL_LAYOUTS = [
    { value: "columns", label: "Groups in columns" },
    { value: "rows", label: "Groups in rows" },
  ];
  /** The accent colours on offer: each palette's lead colour, and the wall's own when it is none of them. */
  const accentOptions = (current: string) => {
    const named = Object.entries(PALETTES).map(([k, p]) => ({ value: p.total, label: k[0]!.toUpperCase() + k.slice(1) }));
    return named.some((o) => o.value.toLowerCase() === current.toLowerCase()) ? named : [...named, { value: current, label: current }];
  };

  /** "Line Chart" as "Line chart"; a run of capitals (CAGR) stays. */
  const sentence = (text: string) => text.replace(/ ([A-Z][a-z]+)/g, (_, w: string) => " " + w.toLowerCase());

  let tab = $state("data");
  let annotated = $derived(Boolean(selected && ANNOTATED.has(selected.type)));
  let current = $derived(
    (tab === "data" && !datasheet) || (tab === "annotations" && !annotated) ? "design" : tab,
  );

  function titleOf(item: ComponentInfo) {
    if (item.type === "reducto.stackedColumn") return sentence(chartTitle(item.state as StackedColumnState));
    if (item.type === "reducto.symbol")
      return (item.state as SymbolState).kind === "check" ? "Checkbox" : "Harvey ball";
    return TITLES[item.type] ?? item.type.replace("reducto.", "");
  }

  /** An element's name in the header picker; same-type elements get a running number. */
  function chipLabel(item: ComponentInfo, i: number) {
    const name = titleOf(item);
    const twins = onSlide.filter((c) => titleOf(c) === name);
    return twins.length > 1 ? `${name} ${onSlide.slice(0, i + 1).filter((c) => titleOf(c) === name).length}` : name;
  }

  const paletteKeys = Object.keys(PALETTES) as PaletteKey[];

  function applyPalette(key: PaletteKey) {
    if (!selected) return;
    const p = PALETTES[key];
    if (selected.type === "reducto.waterfall") {
      const s = selected.state as WaterfallState;
      onCommit(selected.key, {
        ...s,
        totalColor: p.total,
        series: s.series.map((item, i) => ({
          ...item,
          color: p.stepSeries[i % p.stepSeries.length] ?? item.color,
        })),
      });
    } else if (selected.type === "reducto.mekko") {
      const s = selected.state as MekkoState;
      onCommit(selected.key, {
        ...s,
        series: s.series.map((item, i) => ({
          ...item,
          color: p.series[i % p.series.length] ?? item.color,
        })),
      });
    } else if (selected.type === "reducto.stackedColumn") {
      const s = selected.state as StackedColumnState;
      onCommit(selected.key, {
        ...s,
        series: s.series.map((item, i) => ({
          ...item,
          color: p.series[i % p.series.length] ?? item.color,
        })),
      });
    } else if (selected.type === "reducto.gantt") {
      const s = selected.state as GanttState;
      onCommit(selected.key, {
        ...s,
        accentColor: p.series[0],
        milestoneColor: p.total,
      });
    } else if (selected.type === "reducto.tornado") {
      const s = selected.state as TornadoState;
      onCommit(selected.key, {
        ...s,
        leftSeries: { ...s.leftSeries, color: p.total },
        rightSeries: { ...s.rightSeries, color: p.series[0] },
      });
    } else if (selected.type === "reducto.table") {
      onCommit(selected.key, { ...(selected.state as TableState), accentColor: p.total });
    } else if (selected.type === "reducto.agenda") {
      onCommit(selected.key, { ...(selected.state as AgendaState), highlightColor: p.total });
    } else if (selected.type === "reducto.logo-wall") {
      onCommit(selected.key, { ...(selected.state as LogoWallState), accentColor: p.total });
    } else if (selected.type === "reducto.processFlow") {
      onCommit(selected.key, { ...(selected.state as ProcessFlowState), stepColor: p.total, groupColor: p.series[0] });
    } else if (selected.type === "reducto.symbol") {
      onCommit(selected.key, { ...(selected.state as SymbolState), color: p.total });
    } else if (selected.type === "reducto.pie") {
      const s = selected.state as PieState;
      onCommit(selected.key, { ...s, colors: [...p.series, ...p.stepSeries], slices: s.slices.map(({ color: _, ...x }) => x) });
    } else if (selected.type === "reducto.bubble") {
      const s = selected.state as BubbleMatrixState;
      onCommit(selected.key, {
        ...s,
        groups: s.groups.map((item, i) => ({
          ...item,
          color: p.series[i % p.series.length] ?? item.color,
        })),
      });
    }
  }

  function updateArrow(s: WaterfallState, idx: number, patch: Partial<DiffArrow>) {
    if (!selected) return;
    onCommit(selected.key, {
      ...s,
      arrows: s.arrows.map((a, i) => (i === idx ? { ...a, ...patch } : a)),
    });
  }

  const setWaterfall = (wf: WaterfallState, patch: Partial<WaterfallState>) =>
    selected && onCommit(selected.key, { ...wf, ...patch });
</script>

{#snippet numberFormat()}
  {#if selected}
    <NumberFormatRows style={selected.state as NumberStyle} onChange={onNumberFormat} />
  {/if}
{/snippet}

{#snippet units(state: { unitPrefix?: string; unitSuffix?: string; decimals?: number }, decimals: boolean)}
  <Row label="Prefix">
    <Input
      class="cc-input-sm"
      aria-label="Prefix"
      value={state.unitPrefix ?? ""}
      onValueChange={(text) => selected && onCommit(selected.key, { ...state, unitPrefix: text })}
    />
  </Row>
  <Row label="Suffix">
    <Input
      class="cc-input-sm"
      aria-label="Suffix"
      value={state.unitSuffix ?? ""}
      onValueChange={(text) => selected && onCommit(selected.key, { ...state, unitSuffix: text })}
    />
  </Row>
  {#if decimals}
    <Row label="Decimals">
      <Picker
        label="Decimals"
        value={decimalsValue(state.decimals)}
        options={DECIMALS}
        onChange={(v) => selected && onCommit(selected.key, { ...state, decimals: v === "" ? undefined : Number(v) })}
      />
    </Row>
  {/if}
{/snippet}

<aside class="cc-inspector" aria-label="Chart inspector">
  <div class="cc-inspector-head">
    <SlidersHorizontal size={14} />
    {#if selected && onSlide.length > 1}
      <Picker
        label="Element on this slide"
        triggerClass="picker cc-title-picker"
        value={selected.key}
        options={onSlide.map((item, i) => ({ value: item.key, label: chipLabel(item, i) }))}
        onChange={(key) => {
          const item = onSlide.find((c) => c.key === key);
          if (item) onPick(item);
        }}
      />
    {:else}
      <span class="cc-inspector-title">{selected ? titleOf(selected) : "Nothing selected"}</span>
    {/if}
  </div>

  <div class="cc-inspector-body">
    {#if !selected}
      <div class="cc-empty">
        <p>Nothing is selected on this slide: insert a chart, a table or a symbol to edit it here.</p>
        <InsertMenu {model} {view} triggerClass="chip primary" />
      </div>
    {:else}
      <Tabs class="cc-tabs" value={current} onValueChange={(v) => v && (tab = v)}>
        <TabsList class="cc-tabs-list" aria-label="Inspector sections">
          {#if datasheet}
            <TabsTab class="cc-tabs-tab" value="data">Data</TabsTab>
          {/if}
          <TabsTab class="cc-tabs-tab" value="design">Design</TabsTab>
          {#if annotated}
            <TabsTab class="cc-tabs-tab" value="annotations">Annotations</TabsTab>
          {/if}
        </TabsList>

        <TabsPanel class="cc-tabs-panel cc-data-panel" value="data" keepMounted>
          {@render datasheet?.()}
        </TabsPanel>

        <TabsPanel class="cc-tabs-panel" value="design">
          <div class="cc-stack">
            {#if selected.type === "reducto.stackedColumn"}
              {@const columnCharts = onSlide.filter((c) => c.type === "reducto.stackedColumn")}
              <ColumnChartPane
                part="design"
                chart={selected.state as StackedColumnState}
                onCommit={(next) => onCommit(selected.key, next)}
                peers={columnCharts.length - 1}
                onSameScale={() => {
                  const next = sameScale(columnCharts.map((c) => c.state as StackedColumnState));
                  columnCharts.forEach((c, i) => onCommit(c.key, next[i]));
                }}
                {numberFormat}
              />
            {:else if selected.type === "reducto.waterfall"}
              {@const wf = selected.state as WaterfallState}
              <section class="cc-section">
                <span class="cc-section-title">Labels</span>
                {@render units(wf, true)}
                {@render numberFormat()}
              </section>
              <section class="cc-section">
                <span class="cc-section-title">Colours</span>
                <CheckRow
                  label="Rises green, falls red"
                  checked={Boolean(wf.stepColors)}
                  onChange={(on) =>
                    setWaterfall(wf, { stepColors: on ? { increase: "#16A34A", decrease: "#DC2626" } : undefined })}
                />
              </section>
            {:else if selected.type === "reducto.mekko"}
              {@const mk = selected.state as MekkoState}
              {@const columns = mk.columns.map((c, i) => ({ value: String(i), label: c.label }))}
              <section class="cc-section">
                <span class="cc-section-title">Chart</span>
                <CheckRow
                  label="Share bracket"
                  checked={Boolean(mk.bracket)}
                  onChange={(on) =>
                    onCommit(selected.key, {
                      ...mk,
                      bracket: on ? { from: 0, to: Math.min(1, mk.columns.length - 1) } : null,
                    })}
                />
                {#if mk.bracket}
                  <Row label="Bracket" sub>
                    <Picker
                      label="Bracket start"
                      value={String(mk.bracket.from)}
                      options={columns}
                      onChange={(from) => onCommit(selected.key, { ...mk, bracket: { ...mk.bracket!, from: Number(from) } })}
                    />
                    <span class="cc-muted" aria-hidden="true">→</span>
                    <Picker
                      label="Bracket end"
                      value={String(mk.bracket.to)}
                      options={columns}
                      onChange={(to) => onCommit(selected.key, { ...mk, bracket: { ...mk.bracket!, to: Number(to) } })}
                    />
                  </Row>
                {/if}
                <CheckRow
                  label="Other series"
                  checked={Boolean(mk.other)}
                  onChange={(on) => onCommit(selected.key, { ...mk, other: on ? { cutoff: 10 } : null })}
                />
                {#if mk.other}
                  <Row label="Cutoff %" sub>
                    <Input
                      class="cc-input-sm"
                      aria-label="Cutoff %"
                      value={String(mk.other.cutoff ?? 0)}
                      onValueChange={(text) => {
                        const cutoff = Number(text);
                        if (Number.isFinite(cutoff)) onCommit(selected.key, { ...mk, other: { ...mk.other!, cutoff } });
                      }}
                    />
                  </Row>
                {/if}
              </section>
              <section class="cc-section">
                <span class="cc-section-title">Labels</span>
                {@render units(mk, true)}
                {@render numberFormat()}
              </section>
            {:else if selected.type === "reducto.bubble"}
              {@const bb = selected.state as BubbleMatrixState}
              <section class="cc-section">
                <span class="cc-section-title">Axes</span>
                <RangeRow
                  label="X range"
                  min={bb.xMin}
                  max={bb.xMax}
                  onChange={(xMin, xMax) => onCommit(selected.key, { ...bb, xMin, xMax })}
                />
                <RangeRow
                  label="Y range"
                  min={bb.yMin}
                  max={bb.yMax}
                  onChange={(yMin, yMax) => onCommit(selected.key, { ...bb, yMin, yMax })}
                />
              </section>
              <section class="cc-section">
                <span class="cc-section-title">Labels</span>
                {@render numberFormat()}
              </section>
            {:else if selected.type === "reducto.tornado"}
              {@const tn = selected.state as TornadoState}
              <section class="cc-section">
                <span class="cc-section-title">Labels</span>
                <Row label="Decimals">
                  <Picker
                    label="Decimals"
                    value={decimalsValue(tn.decimals)}
                    options={DECIMALS}
                    onChange={(v) => onCommit(selected.key, { ...tn, decimals: v === "" ? undefined : Number(v) })}
                  />
                </Row>
                {@render numberFormat()}
              </section>
            {:else if selected.type === "reducto.sankey"}
              <section class="cc-section">
                <span class="cc-section-title">Labels</span>
                {@render units(selected.state as SankeyState, false)}
                {@render numberFormat()}
              </section>
            {:else if selected.type === "reducto.table"}
              {@const tbl = selected.state as TableState}
              {@const pick = cellPick(tbl)}
              <section class="cc-section">
                <span class="cc-section-title">Cell types</span>
                {#each tbl.columns as col, ci (ci)}
                  <Row label={col.header}>
                    <Picker
                      label={`Cell type for ${col.header}`}
                      value={col.kind}
                      options={CELL_KINDS}
                      onChange={(kind) =>
                        onCommit(selected.key, {
                          ...tbl,
                          columns: tbl.columns.map((c, i) => (i === ci ? { ...c, kind: kind as TableCellKind } : c)),
                        })}
                    />
                  </Row>
                {/each}
              </section>
              <section class="cc-section">
                <span class="cc-section-title">Layout</span>
                <Row label="Row headers">
                  <Picker
                    label="Row headers"
                    value={tbl.rowHeader ?? "plain"}
                    options={ROW_HEADERS}
                    onChange={(v) => onCommit(selected.key, { ...tbl, rowHeader: v as TableState["rowHeader"] })}
                  />
                </Row>
                <Row label="Column headers">
                  <Picker
                    label="Column headers"
                    value={tbl.header ?? "rule"}
                    options={HEADERS}
                    onChange={(v) => onCommit(selected.key, { ...tbl, header: v as TableState["header"] })}
                  />
                </Row>
                <Row label="Row rules">
                  <Picker
                    label="Row rules"
                    value={tbl.rules ?? "solid"}
                    options={RULES}
                    onChange={(v) => onCommit(selected.key, { ...tbl, rules: v as TableState["rules"] })}
                  />
                </Row>
                {#if hasRating(tbl)}
                  <CheckRow
                    label="Rating legend"
                    checked={tbl.legend !== false}
                    onChange={(on) => onCommit(selected.key, { ...tbl, legend: on ? undefined : false })}
                  />
                {/if}
              </section>
              <section class="cc-section">
                <span class="cc-section-title">Cell type override</span>
                <Row label="Row">
                  <Picker label="Row" value={pick.row} options={optionsOf(pick.rows)} onChange={(v) => (cellRow = v)} />
                </Row>
                <Row label="Column">
                  <Picker label="Column" value={pick.col} options={optionsOf(pick.cols)} onChange={(v) => (cellCol = v)} />
                </Row>
                <Row label="Type">
                  <Picker
                    label="Cell type"
                    value={tbl.cellKinds?.[pick.key] ?? COLUMN_DEFAULT}
                    options={[{ value: COLUMN_DEFAULT, label: "Column type" }, ...CELL_KINDS.filter((k) => k.value !== "auto")]}
                    onChange={(v) => onCommit(selected.key, setCellKind(tbl, pick.key, v))}
                  />
                </Row>
                <p class="cc-muted">Auto columns read each cell: ○◔◑◕● make a Harvey ball, ✓ ✗ ☐ yes no make a checkbox, negative to positive make a rating arrow.</p>
              </section>
              <section class="cc-section">
                <span class="cc-section-title">Labels</span>
                {@render numberFormat()}
              </section>
            {:else if selected.type === "reducto.connector"}
              <ConnectorPane
                connector={selected.state as ConnectorState}
                elements={onSlide.flatMap((info, i) =>
                  info.type === "reducto.connector" ? [] : [{ info, name: chipLabel(info, i) }],
                )}
                onCommit={(next) => onCommit(selected.key, next)}
              />
            {:else if selected.type === "reducto.symbol"}
              <SymbolPane symbol={selected.state as SymbolState} onCommit={(next) => onCommit(selected.key, next)} />
            {:else if selected.type === "reducto.logo-wall"}
              {@const wall = selected.state as LogoWallState}
              <section class="cc-section">
                <span class="cc-section-title">Layout</span>
                <Row label="Layout">
                  <Picker
                    label="Layout"
                    value={wall.layout}
                    options={WALL_LAYOUTS}
                    onChange={(v) => onCommit(selected.key, { ...wall, layout: v as LogoWallState["layout"] })}
                  />
                </Row>
                <Row label="Logos per row">
                  <Input
                    class="cc-input-sm"
                    aria-label="Logos per row"
                    inputmode="numeric"
                    placeholder="Auto"
                    value={wall.perRow === undefined ? "" : String(wall.perRow)}
                    onValueChange={(text) => {
                      const n = Number(text);
                      if (text.trim() === "") onCommit(selected.key, { ...wall, perRow: undefined });
                      else if (Number.isInteger(n) && n >= 1) onCommit(selected.key, { ...wall, perRow: n });
                    }}
                  />
                </Row>
                <Row label="Accent colour" swatch={wall.accentColor}>
                  <Picker
                    label="Accent colour"
                    value={wall.accentColor}
                    options={accentOptions(wall.accentColor)}
                    onChange={(v) => onCommit(selected.key, { ...wall, accentColor: v })}
                  />
                </Row>
                <p class="cc-muted">Each logo is a box named after its company: put the picture on it. The accent colour marks highlighted logos and the row labels.</p>
              </section>
            {:else if selected.type === "reducto.pie"}
              <PiePane pie={selected.state as PieState} onCommit={(next) => onCommit(selected.key, next)} {numberFormat} />
            {:else if selected.type === "reducto.processFlow"}
              <ProcessFlowPane flow={selected.state as ProcessFlowState} onCommit={(next) => onCommit(selected.key, next)} />
            {:else if selected.type === "reducto.agenda"}
              {@const ag = selected.state as AgendaState}
              <section class="cc-section">
                <span class="cc-section-title">Agenda</span>
                <Row label="Current chapter">
                  <Picker
                    label="Current chapter"
                    value={ag.current ?? TOC}
                    options={[
                      { value: TOC, label: "None (table of contents)" },
                      ...ag.chapters.map((c) => ({ value: c.title, label: `${"  ".repeat(c.level)}${c.title}` })),
                    ]}
                    onChange={(v) => onCommit(selected.key, { ...ag, current: v === TOC ? null : v })}
                  />
                </Row>
                <Row label="Style">
                  <Picker
                    label="Style"
                    value={ag.style ?? "boxed"}
                    options={[
                      { value: "boxed", label: "Boxed" },
                      { value: "flat", label: "Flat" },
                      { value: "plain", label: "Plain" },
                    ]}
                    onChange={(v) => onCommit(selected.key, { ...ag, style: v as AgendaStyle })}
                  />
                </Row>
                <p class="cc-muted">
                  The chapter list is shared by every agenda copy in the deck; only the highlight is per slide.
                </p>
              </section>
              <section class="cc-section">
                <span class="cc-section-title">Split and visibility</span>
                {#if ag.current !== null}
                  {@const ci = ag.chapters.findIndex((c) => c.title === ag.current)}
                  {@const ch = ag.chapters[ci]}
                  {#if ch}
                    <Row label="Split">
                      <Button
                        class="cc-mini-btn"
                        disabled={ci === 0}
                        onclick={() =>
                          onCommit(selected.key, {
                            ...ag,
                            chapters: ag.chapters.map((c, i) => (i === ci ? { ...c, split: !c.split } : c)),
                          })}
                      >
                        {ch.split ? "Join agendas" : "Split agenda here"}
                      </Button>
                    </Row>
                    <Row label="Other agendas">
                      <Button
                        class="cc-mini-btn"
                        onclick={() =>
                          onCommit(selected.key, {
                            ...ag,
                            chapters: ag.chapters.map((c, i) => (i === ci ? { ...c, hidden: !c.hidden } : c)),
                          })}
                      >
                        {ch.hidden ? "Show in other agendas" : "Hide in other agendas"}
                      </Button>
                    </Row>
                  {/if}
                {:else if ag.chapters.some((c, i) => i > 0 && c.split)}
                  <Row label="Agenda part">
                    <Picker
                      label="Agenda part"
                      value={String(ag.part ?? 0)}
                      options={ag.chapters
                        .filter((c, i) => i === 0 || c.split)
                        .map((c, k) => ({ value: String(k), label: c.title }))}
                      onChange={(v) => onCommit(selected.key, { ...ag, part: Number(v) })}
                    />
                  </Row>
                {/if}
                <p class="cc-muted">
                  A split starts a separate agenda at the current chapter, as for an appendix. A hidden chapter
                  shows only on its own agenda slide.
                </p>
              </section>
              <section class="cc-section">
                <span class="cc-section-title">Chapter slides</span>
                <Row label="Levels">
                  <Picker
                    label="Chapter slide levels"
                    value={slideLevels}
                    options={CHAPTER_LEVELS}
                    onChange={(v) => (slideLevels = v)}
                  />
                </Row>
                <Row label="Slides">
                  <Button class="cc-mini-btn" onclick={() => onChapterSlides(selected, Number(slideLevels))}>
                    <Plus size={14} /> Create missing slides
                  </Button>
                </Row>
                <p class="cc-muted">
                  Each chapter starts at its agenda slide. A new chapter in the datasheet gets a slide, a deleted
                  one loses it, and a reordered one moves its slides with it. A chapter slide followed at once by
                  its first subchapter is hidden in the show.
                </p>
              </section>
            {:else if !NUMBERLESS.has(selected.type)}
              <section class="cc-section">
                <span class="cc-section-title">Labels</span>
                {@render numberFormat()}
              </section>
            {/if}

            <section class="cc-section">
              <span class="cc-section-title">Style</span>
              {#if !UNSIZED.has(selected.type)}
                {@const size = (selected.state as { fontSize?: number | typeof FIT }).fontSize ?? DEFAULT_FONT_SIZE}
                <Row label="Text size">
                  <Picker
                    label="Text size"
                    value={String(size)}
                    options={textSizes(selected.type, size)}
                    onChange={(v) =>
                      onCommit(selected.key, { ...(selected.state as object), fontSize: v === FIT ? FIT : Number(v) })}
                  />
                </Row>
              {/if}
              {#if !UNPAINTED.has(selected.type)}
                <Row label="Palette" top>
                  <div class="cc-palettes">
                    {#each paletteKeys as key (key)}
                      {@const p = PALETTES[key]}
                      <Button class="cc-palette-btn" onclick={() => applyPalette(key)} title={p.label}>
                        <span class="cc-swatches">
                          {#each p.series.slice(0, 3) as c (c)}
                            <span style:background={c}></span>
                          {/each}
                        </span>
                        <span>{p.label.split(" ")[0]}</span>
                      </Button>
                    {/each}
                  </div>
                </Row>
              {/if}
            </section>
          </div>
        </TabsPanel>

        {#if annotated}
          <TabsPanel class="cc-tabs-panel" value="annotations">
            {#if selected.type === "reducto.stackedColumn"}
              <ColumnChartPane
                part="annotations"
                chart={selected.state as StackedColumnState}
                onCommit={(next) => onCommit(selected.key, next)}
              />
            {:else if selected.type === "reducto.waterfall"}
              {@const wf = selected.state as WaterfallState}
              {@const labels = wf.columns.map((c) => c.label)}
              <div class="cc-stack">
                <section class="cc-section">
                  <div class="cc-section-row">
                    <span class="cc-section-title">Difference arrows</span>
                    <Button
                      class="cc-mini-btn"
                      onclick={() =>
                        setWaterfall(wf, {
                          arrows: [
                            ...wf.arrows,
                            { from: labels[0] ?? "", to: labels[labels.length - 1] ?? "", mode: "percent" },
                          ],
                        })}
                    >
                      <Plus /> Arrow
                    </Button>
                  </div>
                  {#if wf.arrows.length === 0}
                    <p class="cc-muted">Add an arrow to compare any two bars.</p>
                  {/if}
                  {#each wf.arrows as arrow, idx (idx)}
                    <Row label={"Arrow " + (idx + 1)}>
                      <Picker
                        label="Arrow start"
                        value={arrow.from}
                        options={optionsOf(labels)}
                        onChange={(from) => updateArrow(wf, idx, { from })}
                      />
                      <span class="cc-muted" aria-hidden="true">→</span>
                      <Picker
                        label="Arrow end"
                        value={arrow.to}
                        options={optionsOf(labels)}
                        onChange={(to) => updateArrow(wf, idx, { to })}
                      />
                      <Picker
                        label="Arrow label"
                        compact
                        value={arrow.mode}
                        options={MODES}
                        onChange={(mode) => updateArrow(wf, idx, { mode: mode as "percent" | "delta" })}
                      />
                      <Button
                        class="cc-del-btn"
                        onclick={() => setWaterfall(wf, { arrows: wf.arrows.filter((_, i) => i !== idx) })}
                        aria-label="Remove arrow"
                      >
                        <Trash2 />
                      </Button>
                    </Row>
                  {/each}
                </section>
              </div>
            {/if}
          </TabsPanel>
        {/if}
      </Tabs>
    {/if}
  </div>
</aside>
