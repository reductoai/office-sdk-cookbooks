/**
 * Headless API for think-cell-style charts in plain PowerPoint: no Svelte, DOM or editor dependencies.
 * The editor views live in `src/editor/`; nothing here may import them (test/boundaries.test.ts).
 */
export {
  DEFAULT_HARVEY_BALL,
  type SymbolState,
  DEFAULT_AGENDA,
  DEFAULT_PIE,
  type PieState,
  DEFAULT_PROCESS_FLOW,
  type ProcessFlowState,
  DEFAULT_TABLE,
  type AgendaState,
  type TableState,
  DEFAULT_BUBBLE_MATRIX,
  DEFAULT_SCATTER,
  DEFAULT_GANTT,
  DEFAULT_MEKKO,
  DEFAULT_SANKEY,
  DEFAULT_CLUSTERED_COLUMN,
  DEFAULT_AREA_CHART,
  DEFAULT_AREA_100_CHART,
  DEFAULT_COMBO_CHART,
  DEFAULT_FOOTBALL_FIELD,
  DEFAULT_LINE_CHART,
  DEFAULT_STACKED_BAR,
  DEFAULT_STACKED_COLUMN,
  DEFAULT_TORNADO,
  DEFAULT_WATERFALL,
  PALETTES,
  type BubbleMatrixState,
  type GanttState,
  type MekkoState,
  type PaletteKey,
  type SankeyState,
  type StackedColumnState,
  type TornadoState,
  type WaterfallState,
  CHART_COMPONENTS,
  DEFAULT_NUMBER_FORMAT,
  type ChartCommon,
  type NumberFormat,
} from "./components/index.ts";
export type { SpecState, ThinkCellChartKind, ThinkCellChartSpec } from "./spec.ts";
export { CHART_CATALOG, type ChartCatalogEntry } from "./catalog.ts";
export { validateChartSpec, type ValidationResult } from "./validate.ts";
export {
  insertThinkCellChart,
  sampleFree,
  type ChartBox,
  type InsertThinkCellOptions,
  type PlacedChart,
} from "./insert.ts";
export {
  ThinkCellDeck,
  ThinkCellSlide,
  type AddChartOptions,
  type AddSlideOptions,
  type ChartSlot,
  type ConnectorAnchor,
  type DeckOptions,
  type SlideChromeOptions,
} from "./deck.ts";
