import type { LayerDefinition } from "../../chart/layers.ts";
// The column family's component: stacked, clustered and 100% columns and bars, combos, and the line and area charts.
import type { PptxComponent } from "@reductoai/pptx/components";
import type { Slide } from "@reductoai/pptx/officejs";
import { type Pt, type Rect, MAX_ROUNDS, bottom, right } from "../../chart/index.ts";
import { emit } from "../../chart/emit.ts";
import type { Scene } from "../../chart/scene.ts";
import { type StackedColumnState, layoutOf } from "../column-state.ts";
import { isLine, isLineChart, lineScene } from "../lines.ts";
import { type ConnectPoint, chartFallback } from "../shared.ts";
import { columnLayout } from "./scene.ts";

export * from "../column-state.ts";
export { columnScene } from "./scene.ts";
export { legendOf, type LegendPosition } from "./data.ts";

/** A line or area chart is drawn by the line scene; every other member of the family by the column scene. */
export const familyScene = (state: StackedColumnState, overlays: readonly LayerDefinition[] = []): Scene =>
  isLineChart(state) ? lineScene(state, overlays) : columnLayout(state, overlays).scene;

/** Points per value unit on the primary axis; null when the axis is not linear (100%, log or cut) or has no bars. */
export function valueScaleOf(state: StackedColumnState): number | null {
  if (isLineChart(state)) return null;
  const { L } = columnLayout(state);
  if (L.D.is100 || L.s.log || L.s.cut || !L.D.barIdx.length) return null;
  return Math.abs(L.s.map(1) - L.s.map(0));
}

/** Same Scale: every linear chart gets the smallest points-per-unit, so equal values are equally long. */
export function sameScale(states: StackedColumnState[]): StackedColumnState[] {
  let out: StackedColumnState[] = states.map((s) => ({ ...s, axisMax: undefined }));
  // Labels past the bar ends take part of the axis, so the scale settles over a few rounds.
  for (let round = 0; round < MAX_ROUNDS; round++) {
    const scales = out.map(valueScaleOf);
    const k = Math.min(...scales.filter((v): v is number => v !== null));
    if (!Number.isFinite(k)) return out;
    out = out.map((s, i) => {
      if (scales[i] === null) return s;
      const { L } = columnLayout(s);
      const foot = L.s.invertT(L.O.edge(L.plot));
      return { ...s, axisMax: foot + L.O.len(L.plot) / k };
    });
  }
  return out;
}

/** Fit Scale to Data: drops the set axis ends (both axes) and tick interval so the scale hugs the data again. */
export function fitScaleToData<S extends StackedColumnState>(state: S): S {
  const { axisMin: _min, axisMax: _max, majorUnit: _unit, secondaryAxisMin: _min2, secondaryAxisMax: _max2, ...rest } = state;
  return rest as S;
}

/** Takes one chart out of a Same Scale group: its own data sets its scale again. */
export function resetScale<S extends StackedColumnState>(state: S): S {
  const { axisMax: _max, ...rest } = state;
  return rest as S;
}

/** Where a universal connector can attach to a column chart, in its own points: each bar's foot and outer segment ends, and line points. */
export function columnChartPoints(state: StackedColumnState): ConnectPoint[] {
  if (isLineChart(state)) return [];
  const { L, linePts } = columnLayout(state);
  const { D, O, s } = L;
  const [a, z] = O.bar ? ["top", "bottom"] : ["left", "right"];
  return D.cols.flatMap((c, ci) => {
    const at = (id: string, label: string, p: Pt): ConnectPoint => ({ id: `${c.label}|${id}`, label: `${c.label} · ${label}`, ...p });
    const pair = (id: string, label: string, r: Rect, p: number) => {
      const [u0, u1] = O.bar ? [r.top, bottom(r)] : [r.left, right(r)];
      return [at(`${id}|a`, `${label} ${a}`, O.pt(u0, p)), at(`${id}|b`, `${label} ${z}`, O.pt(u1, p))];
    };
    const name = (si: number) => D.series[si]!.name;
    return [
      ...(c.segs.length ? pair("", "base", L.colBox(ci), s.map(0)) : []),
      ...c.segs.filter((sg) => sg.value > 0).flatMap((sg) => pair(name(sg.si), name(sg.si), L.segBox(sg), s.map(sg.hi))),
      ...D.lines.flatMap((si) => {
        const p = linePts.get(si)?.[ci];
        return p ? [at(name(si), name(si), p)] : [];
      }),
    ];
  });
}

/** The values each series gives its native chart, by name. */
function nativeOf(scene: Scene): Record<string, (number | null)[]> {
  const m = scene.marks.find((k) => k.kind === "native");
  if (m?.kind !== "native") return {};
  const series: { name: string; values: (number | null)[] }[] =
    m.chart.type === "lines" ? m.chart.series : m.chart.type === "bars" ? [...m.chart.series, ...(m.chart.options.lines ?? [])] : [];
  return Object.fromEntries(series.map((s) => [s.name, s.values]));
}

export function renderStackedColumn(slide: Slide, state: StackedColumnState, offset = { left: 0, top: 0 }, tagId?: string): void {
  const before = slide.shapes.items.length;
  const scene = familyScene(state);
  emit(scene, slide, { x: offset.left, y: offset.top });
  if (!tagId) return;
  const shapes = slide.shapes.items;
  shapes[before]?.tags.add("CHART_STATE", JSON.stringify({ offset, state, native: nativeOf(scene) }));
  for (let i = before; i < shapes.length; i++) {
    shapes[i]!.tags.add("CHART_ID", tagId);
    shapes[i]!.tags.add("CHART_TYPE", "reducto.stackedColumn");
  }
}

/** The element's name as the Elements menu shows it. */
export function chartTitle(s: StackedColumnState): string {
  const lines = s.series.filter(isLine).length;
  const bar = s.orientation === "bar";
  if (lines > 0 && lines === s.series.length) {
    if (s.errorBars?.length) return bar ? (s.errorBars.every(b=>b.caps===false) ? "Dumbbell Chart" : "Football Field") : "Line Chart";
    return bar ? "Profile Chart" : "Line Chart";
  }
  if (lines > 0) return "Combination Chart";
  if (s.area) return layoutOf(s) === "100%" ? "100% Area Chart" : "Area Chart";
  const kind = { stacked: "Stacked", "100%": "100% Stacked", clustered: "Clustered" }[layoutOf(s)];
  return `${kind} ${bar ? "Bar" : "Column"}`;
}

export const stackedColumnComponent: PptxComponent<StackedColumnState> = {
  type: "reducto.stackedColumn",
  fallback: (state) =>
    chartFallback(state, (slide) => {
      // Pin the group's natural bounds to [0, 0, widthPt, heightPt] so datasheet re-renders never shift or resize it.
      const frame = slide.shapes.addGeometricShape("Rectangle", { left: 0, top: 0, width: state.widthPt, height: state.heightPt });
      frame.fill.clear();
      frame.lineFormat.visible = false;
      renderStackedColumn(slide, state);
    }),
};
