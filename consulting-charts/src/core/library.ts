export { boxStats } from "./analytics.ts";
export { compile, type CompileOptions } from "./compile.ts";
export {
  plot,
  bars,
  line,
  area,
  points,
  interval,
  annotate,
  callout,
  averageLine,
  netLine,
  tableRow,
  type Composition,
  referenceLine,
  differenceArrow,
  cagrArrow,
  type Layer,
  type Plot,
} from "./plot.ts";
export type { Scene, Mark, Dropped } from "./chart/scene.ts";
export { renderSvg } from "./svg.ts";
export { validateChartSpec, type ValidationResult } from "./validate.ts";
export { chartSpecJsonSchema, type ChartSpec, type SpecKind, type SpecState } from "./spec.ts";
export { PALETTES, type PaletteKey } from "./components/shared.ts";
export type { Overlay, OverlayContext } from "./chart/overlay.ts";
export {
  layer,
  type CustomLayer,
  type LayerContext,
  type LayerDefinition,
  type LayerOutput,
  type Anchor,
} from "./chart/layers.ts";
export { dumbbell, slopegraph, bump, heatmap, boxPlot, pareto, funnel, treemap, smallMultiples } from "./recipes.ts";
