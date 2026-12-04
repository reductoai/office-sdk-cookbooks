<script lang="ts">
  import { Button } from "@ui-sdk/svelte/button";
  import { Checkbox, CheckboxIndicator } from "@ui-sdk/svelte/checkbox";
  import { Input } from "@ui-sdk/svelte/input";
  import { Tabs, TabsList, TabsPanel, TabsTab } from "@ui-sdk/svelte/tabs";
  import type { Snippet } from "svelte";
  import type { ComponentInfo } from "@reductoai/pptx/editor";
  import {
    ArrowUpDown,
    Check,
    Plus,
    SlidersHorizontal,
    Trash2,
  } from "lucide-svelte";
  import {
    PALETTES,
    type AgendaState,
    type AgendaStyle,
    type ProcessFlowState,
    type PieState,
    type SymbolState,
    type ConnectorState,
    type CellKind,
    type TableCellKind,
    cellKey,
    type TableState,
    type BubbleMatrixState,
    type DiffArrow,
    type GanttState,
    type MekkoState,
    type PaletteKey,
    type SankeyState,
    type StackedColumnState,
    type TornadoState,
    type WaterfallState,
    chartTitle,
    sameScale,
  } from "../core/components/index.ts";
  import ColumnChartPane from "./ColumnChartPane.svelte";
  import PiePane from "./PiePane.svelte";
  import ProcessFlowPane from "./ProcessFlowPane.svelte";
  import SymbolPane from "./SymbolPane.svelte";
  import ConnectorPane from "./ConnectorPane.svelte";
  import Picker from "./Picker.svelte";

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
    { value: "auto", label: "Auto (per cell)" },
  ];
  const COLUMN_DEFAULT = "__column__";
  const CHAPTER_LEVELS = [
    { value: "1", label: "Chapters" },
    { value: "2", label: "Chapters and subchapters" },
    { value: "3", label: "All levels" },
  ];

  let cellRow = $state("");
  let cellCol = $state("");
  let slideLevels = $state("1");

  /** The override picker's cell; it falls back to the first row and column when one is gone. */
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
  }: {
    selected: ComponentInfo | null;
    onSlide: ComponentInfo[];
    onPick: (c: ComponentInfo) => void;
    onCommit: (key: string, next: unknown) => void;
    onChapterSlides: (source: ComponentInfo, levels: number) => void;
    datasheet?: Snippet;
  } = $props();

  const TITLES: Record<string, string> = {
    "reducto.stackedColumn": "Stacked Column",
    "reducto.waterfall": "Stacked Waterfall",
    "reducto.mekko": "Marimekko",
    "reducto.gantt": "Gantt Timeline",
    "reducto.tornado": "Tornado / Butterfly",
    "reducto.bubble": "Bubble 2×2 Matrix",
    "reducto.sankey": "Sankey Flow",
    "reducto.table": "Table",
    "reducto.agenda": "Agenda",
    "reducto.processFlow": "Process Flow",
    "reducto.pie": "Pie / Doughnut",
    "reducto.connector": "Universal Connector",
  };

  let tab = $state("data");
  let current = $derived(!datasheet && tab === "data" ? "annotations" : tab);

  function titleOf(item: ComponentInfo) {
    if (item.type === "reducto.stackedColumn") return chartTitle(item.state as StackedColumnState);
    if (item.type === "reducto.symbol")
      return (item.state as SymbolState).kind === "check" ? "Checkbox" : "Harvey Ball";
    return TITLES[item.type] ?? item.type.replace("reducto.", "");
  }

  /** A chip names its element; same-type elements get a running number. */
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

  let headEl = $state<HTMLElement>();
  let titleEl = $state<HTMLElement>();
  let chipsEl = $state<HTMLElement>();
  let chipsFit = $state(true);

  // The chips stay laid out off-screen, so the head can measure them and fall back to a list.
  function measureChips() {
    if (!headEl || !titleEl || !chipsEl) return;
    const pad = 14 * 2 + 16 + 8 * 2;
    chipsFit = chipsEl.scrollWidth <= headEl.clientWidth - pad - titleEl.offsetWidth;
  }

  $effect(() => {
    void [onSlide.length, selected?.key];
    if (!headEl) return;
    const observer = new ResizeObserver(measureChips);
    observer.observe(headEl);
    measureChips();
    return () => observer.disconnect();
  });
</script>

<aside class="tc-inspector" aria-label="think-cell inspector">
  <div class="tc-inspector-head" bind:this={headEl}>
    <SlidersHorizontal size={14} />
    <span class="tc-inspector-title" bind:this={titleEl}
      >{selected ? titleOf(selected) : "Inspector"}</span
    >
    {#if onSlide.length > 1}
      <div
        class={chipsFit ? "tc-chart-tabs" : "tc-chart-tabs is-measuring"}
        role="group"
        aria-label="Elements on this slide"
        aria-hidden={!chipsFit}
        inert={!chipsFit}
        bind:this={chipsEl}
      >
        {#each onSlide as item, i (item.key)}
          <Button
            class={selected?.key === item.key ? "tc-chart-tab is-active" : "tc-chart-tab"}
            onclick={() => onPick(item)}
          >
            {chipLabel(item, i)}
          </Button>
        {/each}
      </div>
      {#if !chipsFit}
        <div class="tc-chart-list">
          <Picker
            compact
            label="Element on this slide"
            value={selected?.key ?? ""}
            options={onSlide.map((item, i) => ({ value: item.key, label: chipLabel(item, i) }))}
            onChange={(key) => {
              const item = onSlide.find((c) => c.key === key);
              if (item) onPick(item);
            }}
          />
        </div>
      {/if}
    {/if}
  </div>

  <div class="tc-inspector-body">
    {#if !selected}
      <div class="tc-empty">
        <p>No think-cell chart on this slide yet.</p>
        <p class="tc-empty-hint">
          Insert a <strong>Waterfall</strong>, <strong>Marimekko</strong>, or
          <strong>Sankey</strong> from the Elements bar above.
        </p>
      </div>
    {:else}
      <Tabs class="tc-tabs" value={current} onValueChange={(v) => v && (tab = v)}>
        <TabsList class="tc-tabs-list" aria-label="Inspector sections">
          <TabsTab class="tc-tabs-tab" value="data" disabled={!datasheet}>Data</TabsTab>
          <TabsTab class="tc-tabs-tab" value="annotations">Annotations</TabsTab>
          <TabsTab class="tc-tabs-tab" value="style">Style</TabsTab>
        </TabsList>

        <TabsPanel class="tc-tabs-panel tc-data-panel" value="data" keepMounted>
          {@render datasheet?.()}
        </TabsPanel>

        <TabsPanel class="tc-tabs-panel" value="annotations">
          {#if selected.type === "reducto.stackedColumn"}
            {@const columnCharts = onSlide.filter((c) => c.type === "reducto.stackedColumn")}
            <ColumnChartPane
              chart={selected.state as StackedColumnState}
              onCommit={(next) => onCommit(selected.key, next)}
              peers={columnCharts.length - 1}
              onSameScale={() => {
                const next = sameScale(columnCharts.map((c) => c.state as StackedColumnState));
                columnCharts.forEach((c, i) => onCommit(c.key, next[i]));
              }}
            />
          {:else if selected.type === "reducto.waterfall"}
            {@const wf = selected.state as WaterfallState}
            {@const labels = wf.columns.map((c) => c.label)}
            <div class="tc-stack">
              <section class="tc-section">
                <div class="tc-section-row">
                  <span class="tc-section-title">
                    <ArrowUpDown /> Difference Arrows
                  </span>
                  <Button
                    class="tc-mini-btn"
                    onclick={() =>
                      onCommit(selected.key, {
                        ...wf,
                        arrows: [
                          ...wf.arrows,
                          {
                            from: labels[0] ?? "",
                            to: labels[labels.length - 1] ?? "",
                            mode: "percent",
                          },
                        ],
                      })}
                  >
                    <Plus /> Arrow
                  </Button>
                </div>

                {#if wf.arrows.length === 0}
                  <div class="tc-muted">Click "+ Arrow" to compare any two bars.</div>
                {:else}
                  <div class="tc-arrow-list">
                    {#each wf.arrows as arrow, idx (idx)}
                      <div class="tc-arrow-row">
                        <Picker
                          label="Arrow start"
                          value={arrow.from}
                          options={optionsOf(labels)}
                          onChange={(from) => updateArrow(wf, idx, { from })}
                        />
                        <span class="tc-muted">→</span>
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
                          onChange={(mode) =>
                            updateArrow(wf, idx, { mode: mode as "percent" | "delta" })}
                        />
                        <Button
                          class="tc-del-btn"
                          onclick={() =>
                            onCommit(selected.key, {
                              ...wf,
                              arrows: wf.arrows.filter((_, i) => i !== idx),
                            })}
                          aria-label="Remove arrow"
                        >
                          <Trash2 />
                        </Button>
                      </div>
                    {/each}
                  </div>
                {/if}
              </section>

              <section class="tc-section">
                <span class="tc-section-title">Units</span>
                <div class="tc-inline-fields">
                  <label>
                    <span>Prefix</span>
                    <Input
                      class="tc-input-sm"
                      value={wf.unitPrefix ?? ""}
                      onValueChange={(text) => onCommit(selected.key, { ...wf, unitPrefix: text })}
                    />
                  </label>
                  <label>
                    <span>Suffix</span>
                    <Input
                      class="tc-input-sm"
                      value={wf.unitSuffix ?? ""}
                      onValueChange={(text) => onCommit(selected.key, { ...wf, unitSuffix: text })}
                    />
                  </label>
                </div>
              </section>
            </div>
          {:else if selected.type === "reducto.mekko"}
            {@const mk = selected.state as MekkoState}
            <div class="tc-stack">
              <section class="tc-section">
                <div class="tc-section-row">
                  <span class="tc-section-title">Share Bracket</span>
                  <label class="tc-check">
                    <Checkbox
                      class="checkbox"
                      checked={Boolean(mk.bracket)}
                      onCheckedChange={(checked) =>
                        onCommit(selected.key, {
                          ...mk,
                          bracket: checked
                            ? { from: 0, to: Math.min(1, mk.columns.length - 1) }
                            : null,
                        })}
                    >
                      <CheckboxIndicator class="checkbox-mark">
                        <Check aria-hidden="true" />
                      </CheckboxIndicator>
                    </Checkbox>
                    <span>Show</span>
                  </label>
                </div>
                {#if mk.bracket}
                  {@const columns = mk.columns.map((c, i) => ({ value: String(i), label: c.label }))}
                  <div class="tc-arrow-row">
                    <Picker
                      label="Bracket start"
                      value={String(mk.bracket.from)}
                      options={columns}
                      onChange={(from) =>
                        onCommit(selected.key, {
                          ...mk,
                          bracket: { ...mk.bracket!, from: Number(from) },
                        })}
                    />
                    <span class="tc-muted">to</span>
                    <Picker
                      label="Bracket end"
                      value={String(mk.bracket.to)}
                      options={columns}
                      onChange={(to) =>
                        onCommit(selected.key, {
                          ...mk,
                          bracket: { ...mk.bracket!, to: Number(to) },
                        })}
                    />
                  </div>
                {/if}
              </section>

              <section class="tc-section">
                <div class="tc-section-row">
                  <span class="tc-section-title">Other Series</span>
                  <label class="tc-check">
                    <Checkbox
                      class="checkbox"
                      checked={Boolean(mk.other)}
                      onCheckedChange={(checked) =>
                        onCommit(selected.key, { ...mk, other: checked ? { cutoff: 10 } : null })}
                    >
                      <CheckboxIndicator class="checkbox-mark">
                        <Check aria-hidden="true" />
                      </CheckboxIndicator>
                    </Checkbox>
                    <span>Show</span>
                  </label>
                </div>
                {#if mk.other}
                  <div class="tc-inline-fields">
                    <label>
                      <span>Cutoff %</span>
                      <Input
                        class="tc-input-sm"
                        value={String(mk.other.cutoff)}
                        onValueChange={(text) => {
                          const cutoff = Number(text);
                          if (Number.isFinite(cutoff))
                            onCommit(selected.key, { ...mk, other: { ...mk.other!, cutoff } });
                        }}
                      />
                    </label>
                  </div>
                {/if}
              </section>

              <section class="tc-section">
                <span class="tc-section-title">Units</span>
                <div class="tc-inline-fields">
                  <label>
                    <span>Prefix</span>
                    <Input
                      class="tc-input-sm"
                      value={mk.unitPrefix ?? ""}
                      onValueChange={(text) => onCommit(selected.key, { ...mk, unitPrefix: text })}
                    />
                  </label>
                  <label>
                    <span>Suffix</span>
                    <Input
                      class="tc-input-sm"
                      value={mk.unitSuffix ?? ""}
                      onValueChange={(text) => onCommit(selected.key, { ...mk, unitSuffix: text })}
                    />
                  </label>
                </div>
              </section>
            </div>
          {:else if selected.type === "reducto.table"}
            {@const tbl = selected.state as TableState}
            {@const pick = cellPick(tbl)}
            <div class="tc-stack">
              <section class="tc-section">
                <span class="tc-section-title">Cell Types</span>
                {#each tbl.columns as col, ci (ci)}
                  <div class="tc-arrow-row">
                    <span class="tc-muted tc-col-name" title={col.header}>{col.header}</span>
                    <Picker
                      label={`Cell type for ${col.header}`}
                      value={col.kind}
                      options={CELL_KINDS}
                      onChange={(kind) =>
                        onCommit(selected.key, {
                          ...tbl,
                          columns: tbl.columns.map((c, i) =>
                            i === ci ? { ...c, kind: kind as TableCellKind } : c,
                          ),
                        })}
                    />
                  </div>
                {/each}
              </section>
              <section class="tc-section">
                <span class="tc-section-title">Cell Type Override</span>
                <div class="tc-arrow-row">
                  <span class="tc-muted">Row</span>
                  <Picker label="Row" value={pick.row} options={optionsOf(pick.rows)} onChange={(v) => (cellRow = v)} />
                </div>
                <div class="tc-arrow-row">
                  <span class="tc-muted">Column</span>
                  <Picker label="Column" value={pick.col} options={optionsOf(pick.cols)} onChange={(v) => (cellCol = v)} />
                </div>
                <div class="tc-arrow-row">
                  <span class="tc-muted">Type</span>
                  <Picker
                    label="Cell type"
                    value={tbl.cellKinds?.[pick.key] ?? COLUMN_DEFAULT}
                    options={[
                      { value: COLUMN_DEFAULT, label: "Column type" },
                      ...CELL_KINDS.filter((k) => k.value !== "auto"),
                    ]}
                    onChange={(v) => onCommit(selected.key, setCellKind(tbl, pick.key, v))}
                  />
                </div>
                <div class="tc-muted">
                  Auto columns read each cell: ○◔◑◕● make a Harvey ball, ✓ ✗ ☐ yes no make a checkbox.
                </div>
              </section>
            </div>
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
          {:else if selected.type === "reducto.pie"}
            <PiePane pie={selected.state as PieState} onCommit={(next) => onCommit(selected.key, next)} />
          {:else if selected.type === "reducto.processFlow"}
            <ProcessFlowPane
              flow={selected.state as ProcessFlowState}
              onCommit={(next) => onCommit(selected.key, next)}
            />
          {:else if selected.type === "reducto.agenda"}
            {@const ag = selected.state as AgendaState}
            <div class="tc-stack">
              <section class="tc-section">
                <span class="tc-section-title">Current Chapter</span>
                <Picker
                  label="Current chapter"
                  value={ag.current ?? TOC}
                  options={[
                    { value: TOC, label: "None (table of contents)" },
                    ...ag.chapters.map((c) => ({
                      value: c.title,
                      label: `${"  ".repeat(c.level)}${c.title}`,
                    })),
                  ]}
                  onChange={(v) => onCommit(selected.key, { ...ag, current: v === TOC ? null : v })}
                />
                <div class="tc-muted">
                  The chapter list is shared by every agenda copy in the deck; only the highlight is per slide.
                </div>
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
              </section>
              <section class="tc-section">
                <span class="tc-section-title">Split and Visibility</span>
                {#if ag.current !== null}
                  {@const ci = ag.chapters.findIndex((c) => c.title === ag.current)}
                  {@const ch = ag.chapters[ci]}
                  {#if ch}
                    <Button
                      class="tc-mini-btn"
                      disabled={ci === 0}
                      onclick={() =>
                        onCommit(selected.key, {
                          ...ag,
                          chapters: ag.chapters.map((c, i) => (i === ci ? { ...c, split: !c.split } : c)),
                        })}
                    >
                      {ch.split ? "Join agendas" : "Split agenda here"}
                    </Button>
                    <Button
                      class="tc-mini-btn"
                      onclick={() =>
                        onCommit(selected.key, {
                          ...ag,
                          chapters: ag.chapters.map((c, i) => (i === ci ? { ...c, hidden: !c.hidden } : c)),
                        })}
                    >
                      {ch.hidden ? "Show in other agendas" : "Hide in other agendas"}
                    </Button>
                  {/if}
                {:else if ag.chapters.some((c, i) => i > 0 && c.split)}
                  <Picker
                    label="Agenda part"
                    value={String(ag.part ?? 0)}
                    options={ag.chapters
                      .filter((c, i) => i === 0 || c.split)
                      .map((c, k) => ({ value: String(k), label: c.title }))}
                    onChange={(v) => onCommit(selected.key, { ...ag, part: Number(v) })}
                  />
                {/if}
                <div class="tc-muted">
                  A split starts a separate agenda at the current chapter, as for an appendix. A hidden chapter
                  shows only on its own agenda slide.
                </div>
              </section>
              <section class="tc-section">
                <span class="tc-section-title">Chapter Slides</span>
                <Picker
                  label="Chapter slide levels"
                  value={slideLevels}
                  options={CHAPTER_LEVELS}
                  onChange={(v) => (slideLevels = v)}
                />
                <Button class="tc-mini-btn" onclick={() => onChapterSlides(selected, Number(slideLevels))}>
                  <Plus size={14} /> Create missing slides
                </Button>
                <div class="tc-muted">
                  Each chapter starts at its agenda slide. A new chapter in the datasheet gets a slide, a deleted
                  one loses it, and a reordered one moves its slides with it. A chapter slide followed at once by
                  its first subchapter is hidden in the show.
                </div>
              </section>
            </div>
          {:else if selected.type === "reducto.sankey"}
            {@const sk = selected.state as SankeyState}
            <div class="tc-stack">
              <section class="tc-section">
                <span class="tc-section-title">Units</span>
                <div class="tc-inline-fields">
                  <label>
                    <span>Prefix</span>
                    <Input
                      class="tc-input-sm"
                      value={sk.unitPrefix ?? ""}
                      onValueChange={(text) => onCommit(selected.key, { ...sk, unitPrefix: text })}
                    />
                  </label>
                  <label>
                    <span>Suffix</span>
                    <Input
                      class="tc-input-sm"
                      value={sk.unitSuffix ?? ""}
                      onValueChange={(text) => onCommit(selected.key, { ...sk, unitSuffix: text })}
                    />
                  </label>
                </div>
              </section>
            </div>
          {:else}
            <p class="tc-empty-hint">This chart has no annotations.</p>
          {/if}
        </TabsPanel>

        <TabsPanel class="tc-tabs-panel" value="style">
          <section class="tc-section">
            <span class="tc-section-title">Consulting Palette</span>
            <div class="tc-palettes">
              {#each paletteKeys as key (key)}
                {@const p = PALETTES[key]}
                <Button
                  class="tc-palette-btn"
                  onclick={() => applyPalette(key)}
                  title={p.label}
                >
                  <span class="tc-swatches">
                    {#each p.series.slice(0, 3) as c (c)}
                      <span style:background={c}></span>
                    {/each}
                  </span>
                  <span>{p.label.split(" ")[0]}</span>
                </Button>
              {/each}
            </div>
          </section>
        </TabsPanel>
      </Tabs>
    {/if}
  </div>
</aside>
