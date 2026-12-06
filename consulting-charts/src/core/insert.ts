import {
  componentId,
  insertComponent,
  listComponents,
  updateComponent,
  type ComponentInfo,
  type InsertComponentOptions,
  type PptxComponent,
} from "@reductoai/pptx/components";
import type { PowerPointPresentation } from "@reductoai/pptx/officejs";
import {
  DEFAULT_AGENDA,
  DEFAULT_BUBBLE_MATRIX,
  DEFAULT_GANTT,
  DEFAULT_HARVEY_BALL,
  DEFAULT_MEKKO,
  DEFAULT_PIE,
  DEFAULT_PROCESS_FLOW,
  DEFAULT_SANKEY,
  DEFAULT_STACKED_COLUMN,
  DEFAULT_TABLE,
  DEFAULT_LOGO_WALL,
  DEFAULT_TORNADO,
  DEFAULT_WATERFALL,
  PALETTES,
  agendaComponent,
  bubbleMatrixComponent,
  ganttComponent,
  mekkoComponent,
  pieComponent,
  processFlowComponent,
  renderStackedColumn,
  sankeyComponent,
  stackedColumnComponent,
  symbolComponent,
  tableComponent,
  logoWallComponent,
  tornadoComponent,
  waterfallComponent,
  withNumberStyle,
  type BubblePoint,
  type PaletteKey,
} from "./components/index.ts";
import { AgendaState } from "./components/agenda.ts";
import { BubbleMatrixState } from "./components/bubble.ts";
import { GanttState } from "./components/gantt.ts";
import { MekkoState } from "./components/mekko.ts";
import { PieState } from "./components/pie.ts";
import { ProcessFlowState } from "./components/process-flow.ts";
import { SankeyState } from "./components/sankey.ts";
import { StackedColumnState } from "./components/column-state.ts";
import { SymbolState } from "./components/symbol.ts";
import { TableState } from "./components/table.ts";
import { LogoWallState } from "./components/logo-wall.ts";
import { TornadoState } from "./components/tornado.ts";
import { WaterfallState } from "./components/waterfall.ts";
import type { SpecState, SpecKind, ChartSpec } from "./spec.ts";
import { validateChartSpec } from "./validate.ts";

type Palette = (typeof PALETTES)[PaletteKey];
type ComponentEntry<K extends SpecKind> = {
  component: PptxComponent<any>;
  /** The state's schema: it tells which fields a state must have. */
  schema: { shape: Record<string, { safeParse(v: unknown): { success: boolean } }> };
  defaults: object;
  /** Fills kind-specific fields after the spec is merged over the defaults. */
  finish?: (merged: any, state: SpecState<K>, palette: Palette | null) => void;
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
  const ramp = pal ? null : DEFAULT_BUBBLE_MATRIX.groups.map((g) => g.color);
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
  if (merged.valueLine && !merged.valueLine.color)
    merged.valueLine = { ...merged.valueLine, color: undefined };
}

const COMPONENTS: { [K in SpecKind]: ComponentEntry<K> } = {
  stackedColumn: {
    component: stackedColumnComponent,
    schema: StackedColumnState,
    defaults: DEFAULT_STACKED_COLUMN,
    finish: (merged: StackedColumnState, st, pal) => {
      merged.cagrArrows = st.cagrArrows ?? [];
      merged.diffArrows = st.diffArrows ?? [];
      if (pal) merged.series = paint(merged.series, pal);
      blankColors(merged);
    },
  },
  waterfall: {
    component: waterfallComponent,
    schema: WaterfallState,
    defaults: DEFAULT_WATERFALL,
    finish: (merged: WaterfallState, st, pal) => {
      merged.arrows = st.arrows ?? [];
      if (pal && !st.totalColor) merged.totalColor = pal.total;
      if (pal) merged.series = paint(merged.series, pal);
    },
  },
  mekko: {
    component: mekkoComponent,
    schema: MekkoState,
    defaults: DEFAULT_MEKKO,
    finish: (merged: MekkoState, _st, pal) => {
      if (pal) merged.series = paint(merged.series, pal);
    },
  },
  gantt: {
    component: ganttComponent,
    schema: GanttState,
    // Gantt bars take the text colour whatever the palette.
    defaults: DEFAULT_GANTT,
  },
  tornado: {
    component: tornadoComponent,
    schema: TornadoState,
    defaults: DEFAULT_TORNADO,
    finish: (merged: TornadoState, _st, pal) => {
      if (!pal) return;
      const [left, right] = paint([merged.leftSeries, merged.rightSeries], pal);
      merged.leftSeries = left!;
      merged.rightSeries = right!;
    },
  },
  bubble: {
    component: bubbleMatrixComponent,
    schema: BubbleMatrixState,
    defaults: DEFAULT_BUBBLE_MATRIX,
    finish: (merged: BubbleMatrixState, st, pal) => {
      // Without groups, each group a point names gets the next colour, not the sample's.
      if (!st.groups) merged.groups = groupsOf(st.points, pal);
      else if (pal) merged.groups = paint(merged.groups, pal);
    },
  },
  sankey: {
    component: sankeyComponent,
    schema: SankeyState,
    defaults: DEFAULT_SANKEY,
    finish: (merged: SankeyState, st, pal) => {
      if (pal && !st.colors) merged.colors = [...pal.series, ...pal.stepSeries];
    },
  },
  table: {
    component: tableComponent,
    schema: TableState,
    defaults: DEFAULT_TABLE,
    finish: (merged: TableState, st, pal) => {
      if (pal && !st.accentColor) merged.accentColor = pal.series[0]!;
      if (!merged.accentColor) merged.accentColor = DEFAULT_TABLE.accentColor;
      if (!merged.barColor) merged.barColor = DEFAULT_TABLE.barColor;
    },
  },
  logoWall: {
    component: logoWallComponent,
    schema: LogoWallState,
    defaults: DEFAULT_LOGO_WALL,
    finish: (merged: LogoWallState, st, pal) => {
      merged.highlight = st.highlight ?? [];
      if (pal && !st.accentColor) merged.accentColor = pal.series[0]!;
    },
  },
  agenda: {
    component: agendaComponent,
    schema: AgendaState,
    defaults: DEFAULT_AGENDA,
    finish: (merged: AgendaState, st, pal) => {
      merged.current = st.current ?? null;
      if (pal && !st.highlightColor) merged.highlightColor = pal.total;
    },
  },
  processFlow: {
    component: processFlowComponent,
    schema: ProcessFlowState,
    defaults: DEFAULT_PROCESS_FLOW,
    finish: (merged: ProcessFlowState, st, pal) => {
      merged.current = st.current ?? null;
      merged.rows = st.rows ?? [];
      merged.groups = st.groups ?? [];
      if (pal && !st.stepColor) merged.stepColor = pal.total;
      if (pal && !st.groupColor) merged.groupColor = pal.series[0]!;
    },
  },
  pie: {
    component: pieComponent,
    schema: PieState,
    defaults: DEFAULT_PIE,
    finish: (merged: PieState, st, pal) => {
      if (pal && !st.colors) merged.colors = [...pal.series, ...pal.stepSeries];
    },
  },
  symbol: {
    component: symbolComponent,
    schema: SymbolState,
    defaults: DEFAULT_HARVEY_BALL,
    finish: (merged: SymbolState, st, pal) => {
      if (pal && !st.color) merged.color = pal.total;
    },
  },
};

/** A sample state's units, titles and annotations describe its data, so a new chart does not inherit them. */
const SAMPLE_KEYS = [
  ...["unitPrefix", "unitSuffix", "decimals", "secondaryUnit", "sizeTitle", "xSplit", "ySplit"],
  ...["xPrefix", "xSuffix", "yPrefix", "ySuffix", "sizePrefix", "sizeSuffix", "quadrants"],
  ...["xAxisTitle", "yAxisTitle", "cagrArrows", "diffArrows", "arrows", "valueLine", "valueBreak"],
  ...["categoryBreaks", "errorBars", "segmentLabels", "bracket", "baseLabel", "shading"],
];

export function sampleFree<T extends object>(defaults: T): T {
  const out: Record<string, unknown> = structuredClone(defaults) as Record<string, unknown>;
  for (const k of SAMPLE_KEYS) {
    const v = out[k];
    if (v === undefined) continue;
    if (Array.isArray(v)) out[k] = [];
    else if (k.endsWith("Title")) out[k] = "";
    else delete out[k];
  }
  return out as T;
}

function resolveComponentAndState(
  spec: ChartSpec,
  options: InsertChartOptions,
): { component: PptxComponent<any>; state: any } {
  const entry = COMPONENTS[spec.kind] as ComponentEntry<SpecKind>;
  // A spec starts from the fields its state must have. An optional field it leaves out keeps the chart's own
  // fallback, not the sample's value: the sample's today line or owner column describe the sample.
  const needed = Object.entries(sampleFree(entry.defaults)).filter(
    ([field]) => !entry.schema.shape[field]!.safeParse(undefined).success,
  );
  const merged: Record<string, unknown> = { ...Object.fromEntries(needed), ...spec.state };
  if (options.width) merged.widthPt = options.width;
  if (options.height) merged.heightPt = options.height;
  if (options.locale && !spec.state.locale) merged.locale = options.locale;
  if (options.grouping !== undefined && spec.state.grouping === undefined) merged.grouping = options.grouping;
  const pal = options.palette ? PALETTES[options.palette] : null;
  entry.finish?.(merged, spec.state as never, pal);
  return { component: entry.component, state: merged };
}

export type InsertChartOptions = InsertComponentOptions & {
  palette?: PaletteKey;
  /** The BCP 47 locale of the chart's numbers and dates, such as "de-DE"; a spec's own `locale` wins. Default "en-US". */
  locale?: string;
  /** Whether the chart groups thousands; a spec's own `grouping` wins. Default true. */
  grouping?: boolean;
  /**
   * When `false` (default for native `c:chart`-backed charts like `stackedColumn`), emits the
   * native chart and its managed annotations as top-level slide siblings linked by `CHART_ID`
   * tags, so clicking the bars opens PowerPoint's native Chart UI.
   * Set `true` to wrap in a single `p:grpSp` component carrier.
   */
  grouped?: boolean;
};

export type ChartBox = { left: number; top: number; width: number; height: number };

/** A chart on a slide: its id and type, the state it drew, and the box it fills. */
export type PlacedChart = {
  id: string;
  type: string;
  slide: number;
  state: unknown;
  box: ChartBox;
  /** The component carrier; absent when a column chart is native slide siblings tagged `CHART_ID`. */
  component?: ComponentInfo;
};

/** Inserts a validated chart onto an existing `PowerPointPresentation`. */
export async function insertChart(
  deck: PowerPointPresentation,
  spec: ChartSpec,
  options: InsertChartOptions = {},
): Promise<PlacedChart> {
  const check = validateChartSpec(spec);
  if (!check.ok) {
    throw new Error(`Invalid ${spec.kind} chart spec:\n- ${check.errors.join("\n- ")}`);
  }
  const { component, state } = resolveComponentAndState(spec, options);
  if (deck.slides.items.length === 0) deck.slides.add();
  const slideIndex = options.slide ?? 0;
  const slide = deck.slides.items[slideIndex];
  if (!slide) throw new Error(`Slide ${slideIndex} does not exist`);
  if (spec.kind === "stackedColumn" && !options.grouped) {
    const id = options.id ?? componentId();
    const at = { left: options.left ?? 48, top: options.top ?? 96 };
    withNumberStyle(state, () => renderStackedColumn(slide, state, at, id));
    const box = { ...at, width: state.widthPt, height: state.heightPt };
    return { id, type: component.type, slide: slideIndex, state, box };
  }
  const info = await insertComponent(deck, component, state, options);
  const shape = slide.shapes.items.find((s) => s.name === `${info.type}:${info.id}`);
  if (!shape) throw new Error(`${info.type}:${info.id} is not on slide ${slideIndex}`);
  const box = { left: shape.left, top: shape.top, width: shape.width, height: shape.height };
  return {
    id: info.id,
    type: info.type,
    slide: info.slide,
    state: info.state,
    box,
    component: info,
  };
}

/** A chart element found in a deck: its spec kind, id, slide and the state it was drawn from. */
export type FoundChart = { id: string; kind: SpecKind; slide: number; state: any };

const kindOfType = (type: string) =>
  (Object.keys(COMPONENTS) as SpecKind[]).find(
    (k) => COMPONENTS[k].component.type === type,
  );

const tagOf = (s: { tags: { items: { key: string; value: string }[] } }, key: string) =>
  s.tags.items.find((t) => t.key === key)?.value;

/** Every chart element in an opened deck, component carriers and native column charts alike. */
export function readCharts(deck: PowerPointPresentation): FoundChart[] {
  const out: FoundChart[] = [];
  for (const info of listComponents(deck)) {
    const kind = kindOfType(info.type);
    if (kind && info.state) out.push({ id: info.key, kind, slide: info.slide, state: info.state });
  }
  deck.slides.items.forEach((slide, si) => {
    for (const shape of slide.shapes.items) {
      const raw = tagOf(shape, "CHART_STATE");
      const id = tagOf(shape, "CHART_ID");
      if (!raw || !id) continue;
      out.push({ id, kind: "stackedColumn", slide: si, state: JSON.parse(raw).state });
    }
  });
  return out;
}

/** Redraws a chart in an opened deck with \`patch\` merged over its state, as a datasheet edit does. */
export async function updateChart(
  deck: PowerPointPresentation,
  id: string,
  patch: Record<string, unknown>,
): Promise<FoundChart> {
  const found = readCharts(deck).find((c) => c.id === id);
  if (!found) throw new Error(`No chart element ${id} in this deck`);
  const state = { ...found.state, ...patch };
  const check = validateChartSpec({ kind: found.kind, state } as ChartSpec);
  if (!check.ok) throw new Error(`Invalid ${found.kind} update:\n- ${check.errors.join("\n- ")}`);
  const slide = deck.slides.items[found.slide]!;
  const mine = slide.shapes.items.filter((s) => tagOf(s, "CHART_ID") === id);
  if (mine.length === 0) {
    await updateComponent(deck, COMPONENTS[found.kind].component, id, state);
    return { ...found, state };
  }
  const { offset } = JSON.parse(mine.map((s) => tagOf(s, "CHART_STATE")).find(Boolean)!);
  for (const s of mine) s.delete();
  withNumberStyle(state, () => renderStackedColumn(slide, state, offset, id));
  return { ...found, state };
}

/**
 * Folds edits made in PowerPoint's own chart data (a native chart cache) back into each column chart's state and
 * redraws its labels; returns how many it redrew.
 */
export async function syncNativeEdits(deck: PowerPointPresentation): Promise<number> {
  let n = 0;
  for (const slide of deck.slides.items) {
    for (const shape of slide.shapes.items) {
      const raw = tagOf(shape, "CHART_STATE");
      const id = tagOf(shape, "CHART_ID");
      if (!raw || !id || shape.type !== "Chart") continue;
      const { state, native } = JSON.parse(raw) as {
        state: StackedColumnState;
        native?: Record<string, (number | null)[]>;
      };
      if (!native) continue;
      const columns = state.columns.map((col) => ({ ...col, values: [...col.values] }));
      let changed = false;
      for (const ser of shape.getChart().series.items) {
        const si = state.series.findIndex((x) => x.name === ser.name);
        const was = native[ser.name ?? ""];
        if (si < 0 || !was) continue;
        ser.values.forEach((v, ci) => {
          const col = columns[ci];
          // Only a value the chart wrote as-is (not scaled to 100% or squashed by a break) maps back.
          if (!col || v === was[ci] || was[ci] !== col.values[si]) return;
          col.values[si] = v;
          changed = true;
        });
      }
      if (!changed) continue;
      await updateChart(deck, id, { columns });
      n++;
    }
  }
  return n;
}
