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
  type PaletteKey,
} from "./components/index.ts";
import type { StackedColumnState } from "./components/column-state.ts";
import type { ChartSpec, SpecKind, SpecState } from "./spec.ts";
import { compile, resolveState } from "./compile.ts";
import { validateChartSpec } from "./validate.ts";

import { chartFallback } from "./components/shared.ts";
import { emit } from "./chart/emit.ts";

function analyticComponent<K extends SpecKind>(kind: K): PptxComponent<SpecState<K>> {
  return {
    type: "reducto." + kind,
    fallback: (state) => chartFallback(state, (slide) => emit(compile({ kind, state } as ChartSpec), slide)),
  };
}

const COMPONENTS: Record<SpecKind, PptxComponent<any>> = {
  stackedColumn: stackedColumnComponent,
  waterfall: waterfallComponent,
  mekko: mekkoComponent,
  gantt: ganttComponent,
  tornado: tornadoComponent,
  bubble: bubbleMatrixComponent,
  sankey: sankeyComponent,
  table: tableComponent,
  logoWall: logoWallComponent,
  agenda: agendaComponent,
  processFlow: processFlowComponent,
  pie: pieComponent,
  heatmap: analyticComponent("heatmap"),
  bump: analyticComponent("bump"),
  smallMultiples: analyticComponent("smallMultiples"),
  boxPlot: analyticComponent("boxPlot"),
  funnel: analyticComponent("funnel"),
  treemap: analyticComponent("treemap"),
  symbol: symbolComponent,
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
  const component = COMPONENTS[spec.kind];
  const state = resolveState(spec, options);
  if (deck.slides.items.length === 0) deck.slides.add();
  const slideIndex = options.slide ?? 0;
  const slide = deck.slides.items[slideIndex];
  if (!slide) throw new Error(`Slide ${slideIndex} does not exist`);
  if (spec.kind === "stackedColumn" && !options.grouped) {
    const id = options.id ?? componentId();
    const at = { left: options.left ?? 48, top: options.top ?? 96 };
    withNumberStyle(state, () => renderStackedColumn(slide, state as StackedColumnState, at, id));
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
    (k) => COMPONENTS[k].type === type,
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
    await updateComponent(deck, COMPONENTS[found.kind], id, state);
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
