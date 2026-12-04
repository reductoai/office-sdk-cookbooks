import {
  componentId,
  insertComponent,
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
  DEFAULT_TORNADO,
  DEFAULT_WATERFALL,
  PALETTES,
  agendaComponent,
  bubbleMatrixComponent,
  fitProcessFlow,
  ganttComponent,
  mekkoComponent,
  pieComponent,
  processFlowComponent,
  renderStackedColumn,
  sankeyComponent,
  stackedColumnComponent,
  symbolComponent,
  tableComponent,
  tornadoComponent,
  waterfallComponent,
  withNumberFormat,
  type AgendaState,
  type BubbleMatrixState,
  type BubblePoint,
  type GanttState,
  type MekkoState,
  type NumberFormat,
  type PaletteKey,
  type PieState,
  type ProcessFlowState,
  type SankeyState,
  type SymbolState,
  type TableState,
  type StackedColumnState,
  type TornadoState,
  type WaterfallState,
} from "./components/index.ts";
import type { SpecState, ThinkCellChartKind, ThinkCellChartSpec } from "./spec.ts";
import { validateChartSpec } from "./validate.ts";

type Palette = (typeof PALETTES)[PaletteKey];
type ComponentEntry<K extends ThinkCellChartKind> = {
  component: PptxComponent<any>;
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

/** An empty annotation colour takes its series' colour (error bars) or the default (value line). */
function blankColors(merged: StackedColumnState): void {
  const colorOf = (name: string) => merged.series.find((s) => s.name === name)?.color || "#334155";
  merged.errorBars = merged.errorBars?.map((b) => ({ ...b, color: b.color || colorOf(b.from) }));
  if (merged.valueLine && !merged.valueLine.color)
    merged.valueLine = { ...merged.valueLine, color: undefined };
}

const COMPONENTS: { [K in ThinkCellChartKind]: ComponentEntry<K> } = {
  stackedColumn: {
    component: stackedColumnComponent,
    defaults: DEFAULT_STACKED_COLUMN,
    finish: (merged: StackedColumnState, st, pal) => {
      merged.cagrArrows = st.cagrArrows ?? [];
      merged.diffArrows = st.diffArrows ?? [];
      if (st.area) {
        // The column defaults' labels, totals and legend do not suit an area chart.
        for (const k of ["segmentLabels", "showTotals", "legendPosition", "legendLayout"] as const)
          if (st[k] === undefined) delete merged[k];
      }
      if (pal) merged.series = paint(merged.series, pal);
      blankColors(merged);
    },
  },
  waterfall: {
    component: waterfallComponent,
    defaults: DEFAULT_WATERFALL,
    finish: (merged: WaterfallState, st, pal) => {
      merged.arrows = st.arrows ?? [];
      if (pal && !st.totalColor) merged.totalColor = pal.total;
      if (pal) merged.series = paint(merged.series, pal);
    },
  },
  mekko: {
    component: mekkoComponent,
    defaults: DEFAULT_MEKKO,
    finish: (merged: MekkoState, _st, pal) => {
      if (pal) merged.series = paint(merged.series, pal);
    },
  },
  gantt: {
    component: ganttComponent,
    defaults: DEFAULT_GANTT,
    finish: (merged: GanttState, st, pal) => {
      if (pal && !st.accentColor) merged.accentColor = pal.series[0]!;
    },
  },
  tornado: {
    component: tornadoComponent,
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
    defaults: DEFAULT_BUBBLE_MATRIX,
    finish: (merged: BubbleMatrixState, st, pal) => {
      // Without groups, each group a point names gets the next colour, not the sample's.
      if (!st.groups) merged.groups = groupsOf(st.points, pal);
      else if (pal) merged.groups = paint(merged.groups, pal);
    },
  },
  sankey: {
    component: sankeyComponent,
    defaults: DEFAULT_SANKEY,
    finish: (merged: SankeyState, st, pal) => {
      if (pal && !st.colors) merged.colors = [...pal.series, ...pal.stepSeries];
    },
  },
  table: {
    component: tableComponent,
    defaults: DEFAULT_TABLE,
    finish: (merged: TableState, st, pal) => {
      if (pal && !st.accentColor) merged.accentColor = pal.series[0]!;
      if (!merged.accentColor) merged.accentColor = DEFAULT_TABLE.accentColor;
      if (!merged.barColor) merged.barColor = DEFAULT_TABLE.barColor;
    },
  },
  agenda: {
    component: agendaComponent,
    defaults: DEFAULT_AGENDA,
    finish: (merged: AgendaState, st, pal) => {
      merged.current = st.current ?? null;
      if (pal && !st.highlightColor) merged.highlightColor = pal.total;
    },
  },
  processFlow: {
    component: processFlowComponent,
    defaults: DEFAULT_PROCESS_FLOW,
    finish: (merged: ProcessFlowState, st, pal) => {
      merged.current = st.current ?? null;
      merged.rows = st.rows ?? [];
      merged.groups = st.groups ?? [];
      if (pal && !st.stepColor) merged.stepColor = pal.total;
      if (pal && !st.groupColor) merged.groupColor = pal.series[0]!;
      merged.heightPt = fitProcessFlow(merged).heightPt;
    },
  },
  pie: {
    component: pieComponent,
    defaults: DEFAULT_PIE,
    finish: (merged: PieState, st, pal) => {
      if (!("title" in st)) merged.title = undefined;
      if (pal && !st.colors) merged.colors = [...pal.series, ...pal.stepSeries];
    },
  },
  symbol: {
    component: symbolComponent,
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
  spec: ThinkCellChartSpec,
  options: InsertThinkCellOptions,
): { component: PptxComponent<any>; state: any } {
  const entry = COMPONENTS[spec.kind] as ComponentEntry<ThinkCellChartKind>;
  const merged: Record<string, unknown> = { ...sampleFree(entry.defaults), ...spec.state };
  if (options.width) merged.widthPt = options.width;
  if (options.height) merged.heightPt = options.height;
  if (options.numberFormat || spec.state.numberFormat)
    merged.numberFormat = { ...options.numberFormat, ...spec.state.numberFormat };
  const pal = options.palette ? PALETTES[options.palette] : null;
  entry.finish?.(merged, spec.state as never, pal);
  return { component: entry.component, state: merged };
}

export type InsertThinkCellOptions = InsertComponentOptions & {
  palette?: PaletteKey;
  /** The labels' decimal mark and thousands separator; a spec's own `numberFormat` wins. */
  numberFormat?: Partial<NumberFormat>;
  /**
   * When `false` (default for native `c:chart`-backed charts like `stackedColumn`), emits the
   * native chart and its managed annotations as top-level slide siblings linked by `THINKCELL_ID`
   * tags — identical to real think-cell so clicking the bars opens PowerPoint's native Chart UI.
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
  /** The component carrier; absent when a column chart is native slide siblings tagged `THINKCELL_ID`. */
  component?: ComponentInfo;
};

/** Inserts a validated think-cell chart onto an existing `PowerPointPresentation`. */
export async function insertThinkCellChart(
  deck: PowerPointPresentation,
  spec: ThinkCellChartSpec,
  options: InsertThinkCellOptions = {},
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
    withNumberFormat(state.numberFormat, () => renderStackedColumn(slide, state, at, id));
    const box = { ...at, width: state.widthPt, height: state.heightPt };
    return { id, type: component.type, slide: slideIndex, state, box };
  }
  const height = spec.kind === "processFlow" ? state.heightPt : options.height;
  const info = await insertComponent(deck, component, state, { ...options, height });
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
