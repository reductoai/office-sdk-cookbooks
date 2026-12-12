import { heatmapScene, bumpScene, smallMultiplesScene, boxPlotScene, funnelScene, treemapScene } from "./analytics.ts";
import type { Composition } from "./plot.ts";
import type { Overlay } from "./chart/overlay.ts";
import { familyScene } from "./components/column/index.ts";
import type { Scene } from "./chart/scene.ts";
import { isLocale } from "./chart/intl.ts";
import { PALETTES, withNumberStyle, type BubblePoint, type PaletteKey } from "./components/index.ts";
import { agendaScene, type AgendaState } from "./components/agenda.ts";
import { bubbleScene, type BubbleMatrixState } from "./components/bubble.ts";
import { ganttScene, type GanttState } from "./components/gantt.ts";
import { mekkoScene, type MekkoState } from "./components/mekko.ts";
import { pieScene, type PieState } from "./components/pie.ts";
import { processFlowScene, type ProcessFlowState } from "./components/process-flow.ts";
import { sankeyScene, type SankeyState } from "./components/sankey.ts";
import type { StackedColumnState } from "./components/column-state.ts";
import { symbolScene, type SymbolState } from "./components/symbol.ts";
import { tableScene, type TableState } from "./components/table.ts";
import { logoWallScene, type LogoWallState } from "./components/logo-wall.ts";
import { tornadoScene, type TornadoState } from "./components/tornado.ts";
import { waterfallScene, type WaterfallState } from "./components/waterfall.ts";
import type { SpecState, SpecKind, ChartSpec } from "./spec.ts";
import { validateChartSpec } from "./validate.ts";

type Palette = (typeof PALETTES)[PaletteKey];
type States = {
  stackedColumn: StackedColumnState;
  waterfall: WaterfallState;
  mekko: MekkoState;
  gantt: GanttState;
  tornado: TornadoState;
  bubble: BubbleMatrixState;
  sankey: SankeyState;
  table: TableState;
  logoWall: LogoWallState;
  agenda: AgendaState;
  processFlow: ProcessFlowState;
  pie: PieState;
  heatmap: Parameters<typeof heatmapScene>[0];
  bump: Parameters<typeof bumpScene>[0];
  smallMultiples: Parameters<typeof smallMultiplesScene>[0];
  boxPlot: Parameters<typeof boxPlotScene>[0];
  funnel: Parameters<typeof funnelScene>[0];
  treemap: Parameters<typeof treemapScene>[0];
  symbol: SymbolState;
};
type ComponentEntry<K extends SpecKind> = {
  scene: (state: States[K], overlays?: readonly Overlay[]) => Scene;
  defaults: Partial<SpecState<K>>;
  /** Fills kind-specific fields after the spec is merged over the defaults. */
  finish?: (merged: States[K], state: SpecState<K>, palette: Palette | null) => void;
};

/** Gives each series without a color the palette's colour for its position. */
function paint<T extends { color: string }>(list: T[], pal: Palette): T[] {
  // Past the palette's series colours come its step greys, then neutral greys, so no two series match.
  const ramp = [...new Set([...pal.series, ...pal.stepSeries, "#94A3B8", "#475569", "#E2E8F0"])];
  return list.map((ser, i) => ({ ...ser, color: ser.color || ramp[i % ramp.length]! }));
}

/** One group per distinct point group, in order of first appearance. */
function groupsOf(points: BubblePoint[], pal: Palette | null): BubbleMatrixState["groups"] {
  const names = [...new Set(points.map((pt) => pt.group))];
  const ramp = pal ? null : ["#1F5FD6", "#8DB8F2", "#D0D0D0"];
  const groups = names.map((name, i) => ({ name, color: ramp ? ramp[i % ramp.length]! : "" }));
  return pal ? paint(groups, pal) : groups;
}

/** An empty annotation colour takes its series' colour (football field bars) or the default (error bar, value line). */
function blankColors(merged: StackedColumnState): void {
  const colorOf = (name: string) => merged.series.find((s) => s.name === name)?.color || "#334155";
  merged.errorBars = merged.errorBars?.map((b) => ({
    ...b,
    color: b.color || ((b.weight ?? 0) >= 4 ? colorOf(b.from) : undefined),
  }));
  if (merged.valueLine && !merged.valueLine.color) merged.valueLine = { ...merged.valueLine, color: undefined };
}

const standard = { widthPt: 864, heightPt: 392 };

const DEFINITIONS: { [K in SpecKind]: ComponentEntry<K> } = {
  stackedColumn: {
    scene: familyScene,
    defaults: { ...standard },
    finish: (merged: StackedColumnState, st, pal) => {
      merged.cagrArrows = st.cagrArrows ?? [];
      merged.diffArrows = st.diffArrows ?? [];
      if (pal) merged.series = paint(merged.series, pal);
      blankColors(merged);
    },
  },
  waterfall: {
    scene: waterfallScene,
    defaults: { ...standard, totalColor: "#2563EB" },
    finish: (merged: WaterfallState, st, pal) => {
      merged.arrows = st.arrows ?? [];
      if (pal && !st.totalColor) merged.totalColor = pal.total;
      if (pal) merged.series = paint(merged.series, pal);
    },
  },
  mekko: {
    scene: mekkoScene,
    defaults: { ...standard },
    finish: (merged: MekkoState, _st, pal) => {
      if (pal) merged.series = paint(merged.series, pal);
    },
  },
  gantt: {
    scene: ganttScene,
    defaults: { ...standard, accentColor: "#000000", summaryColor: "#000000", milestoneColor: "#000000" },
  },
  tornado: {
    scene: tornadoScene,
    defaults: {
      ...standard,
      mode: "tornado",
      leftSeries: { name: "Downside (-10% driver)", color: "#B91C1C" },
      rightSeries: { name: "Upside (+10% driver)", color: "#1E3A5F" },
    },
    finish: (merged: TornadoState, _st, pal) => {
      if (!pal) return;
      const [left, right] = paint([merged.leftSeries, merged.rightSeries], pal);
      merged.leftSeries = left!;
      merged.rightSeries = right!;
    },
  },
  bubble: {
    scene: bubbleScene,
    defaults: { ...standard, xAxisTitle: "", yAxisTitle: "" },
    finish: (merged: BubbleMatrixState, st, pal) => {
      // Without groups, each group a point names gets the next colour, not the sample's.
      if (!st.groups) merged.groups = groupsOf(st.points, pal);
      else if (pal) merged.groups = paint(merged.groups, pal);
    },
  },
  sankey: {
    scene: sankeyScene,
    defaults: { ...standard },
    finish: (merged: SankeyState, st, pal) => {
      if (pal && !st.colors) merged.colors = [...pal.series, ...pal.stepSeries];
    },
  },
  table: {
    scene: tableScene,
    defaults: { ...standard },
    finish: (merged: TableState, st, pal) => {
      if (pal && !st.accentColor) merged.accentColor = pal.series[0]!;
      if (!merged.accentColor) merged.accentColor = "#000000";
      if (!merged.barColor) merged.barColor = "#D9D9D9";
    },
  },
  logoWall: {
    scene: logoWallScene,
    defaults: { ...standard, layout: "columns", accentColor: "#A61C1C" },
    finish: (merged: LogoWallState, st, pal) => {
      merged.highlight = st.highlight ?? [];
      if (pal && !st.accentColor) merged.accentColor = pal.series[0]!;
    },
  },
  agenda: {
    scene: agendaScene,
    defaults: { ...standard, agendaId: "agenda", highlightColor: "#A61C1C", fillColor: "#E7E6E6" },
    finish: (merged: AgendaState, st, pal) => {
      merged.current = st.current ?? null;
      if (pal && !st.highlightColor) merged.highlightColor = pal.total;
    },
  },
  processFlow: {
    scene: processFlowScene,
    defaults: {
      ...standard,
      numbered: true,
      showRowTitles: true,
      striping: "none",
      stepColor: "#A61C1C",
      groupColor: "#7F1D1D",
    },
    finish: (merged: ProcessFlowState, st, pal) => {
      merged.current = st.current ?? null;
      merged.rows = st.rows ?? [];
      merged.groups = st.groups ?? [];
      if (pal && !st.stepColor) merged.stepColor = pal.total;
      if (pal && !st.groupColor) merged.groupColor = pal.series[0]!;
    },
  },
  pie: {
    scene: pieScene,
    defaults: {
      widthPt: 416,
      heightPt: 300,
      holePct: 50,
      order: "sheet-cw",
      rotation: 0,
      labelContent: "percent",
      categories: "outside",
      colors: ["#1E3A5F", "#2E6F9E", "#7CB4D8", "#CBD5E1", "#64748B", "#94A3B8"],
    },
    finish: (merged: PieState, st, pal) => {
      if (pal && !st.colors) merged.colors = [...pal.series, ...pal.stepSeries];
    },
  },
  heatmap: {
    scene: heatmapScene,
    defaults: standard,
    finish: (s, _, pal) => {
      if (pal && !s.colors) s.colors = [...pal.series];
    },
  },
  bump: {
    scene: bumpScene,
    defaults: standard,
    finish: (s, _, pal) => {
      if (pal && !s.colors) s.colors = [...pal.series];
    },
  },
  smallMultiples: {
    scene: smallMultiplesScene,
    defaults: standard,
    finish: (s, _, pal) => {
      if (pal && !s.colors) s.colors = [...pal.series];
    },
  },
  boxPlot: {
    scene: boxPlotScene,
    defaults: standard,
    finish: (s, _, pal) => {
      if (pal && !s.colors) s.colors = [...pal.series];
    },
  },
  funnel: {
    scene: funnelScene,
    defaults: standard,
    finish: (s, _, pal) => {
      if (pal && !s.colors) s.colors = [...pal.series];
    },
  },
  treemap: {
    scene: treemapScene,
    defaults: standard,
    finish: (s, _, pal) => {
      if (pal && !s.colors) s.colors = [...pal.series];
    },
  },
  symbol: {
    scene: symbolScene,
    defaults: { widthPt: 18, heightPt: 18, fill: 0.5, mark: "check", color: "#000000" },
    finish: (merged: SymbolState, st, pal) => {
      if (pal && !st.color) merged.color = pal.total;
    },
  },
};

export function resolveState<K extends SpecKind>(spec: { kind: K; state: SpecState<K> }, options: CompileOptions) {
  const entry = DEFINITIONS[spec.kind];
  const check = validateChartSpec(spec as ChartSpec);
  if (!check.ok) throw new Error(`Invalid ${spec.kind} chart spec:\n- ${check.errors.join("\n- ")}`);
  const merged: Record<string, unknown> = { ...structuredClone(entry.defaults), ...spec.state };
  if (options.width !== undefined) merged.widthPt = options.width;
  if (options.height !== undefined) merged.heightPt = options.height;
  if (options.locale && !spec.state.locale) merged.locale = options.locale;
  if (options.grouping !== undefined && spec.state.grouping === undefined) merged.grouping = options.grouping;
  for (const key of ["widthPt", "heightPt", "fontSize"]) {
    const v = merged[key];
    if (key === "fontSize" && spec.kind === "table" && v === "fit") continue;
    if (v !== undefined && (typeof v !== "number" || !Number.isFinite(v) || v <= 0))
      throw new RangeError(`${key} must be finite and positive`);
  }
  if (typeof merged.locale === "string" && !isLocale(merged.locale)) throw new RangeError("Invalid locale");
  const pal = options.palette ? PALETTES[options.palette] : null;
  const state = merged as unknown as States[K] & { locale?: string; grouping?: boolean };
  entry.finish?.(state, spec.state, pal);
  return state;
}

export type CompileOptions = {
  width?: number;
  height?: number;
  palette?: PaletteKey;
  locale?: string;
  grouping?: boolean;
  overlays?: readonly Overlay[];
};

/** Resolve the same defaults and formatting as insertChart, without creating a slide. */
export function compile(spec: ChartSpec | Composition, options: CompileOptions = {}): Scene {
  if (spec.kind === "composition") {
    const state = resolveState<"stackedColumn">(spec.spec, options);
    return withNumberStyle(state, () => familyScene(state, [...spec.layers, ...(options.overlays ?? [])]));
  }
  if (options.overlays?.length && spec.kind !== "waterfall" && spec.kind !== "stackedColumn")
    throw new Error("Overlays require a Cartesian or waterfall chart");
  return layout(spec, options);
}

function layout<K extends SpecKind>(spec: { kind: K; state: SpecState<K> }, options: CompileOptions): Scene {
  const state = resolveState<K>(spec, options);
  return withNumberStyle(state, () => DEFINITIONS[spec.kind].scene(state, options.overlays));
}
