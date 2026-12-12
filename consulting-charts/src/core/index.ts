/**
 * Headless API for consulting-style charts (waterfall, Marimekko, Sankey, Gantt, ...) in plain PowerPoint: no Svelte, DOM or editor dependencies.
 * The editor views live in `src/editor/`; nothing here may import them (test/boundaries.test.ts).
 */
export {
  connectPoints,
  type ConnectorArrows,
  type ConnectorDash,
  type ConnectorRoute,
  type ConnectorState,
  DEFAULT_HARVEY_BALL,
  type SymbolState,
  DEFAULT_AGENDA,
  DEFAULT_PIE,
  type PieState,
  DEFAULT_PROCESS_FLOW,
  DEFAULT_VALUE_CHAIN,
  type ProcessFlowState,
  DEFAULT_TABLE,
  DEFAULT_TRENDS_TABLE,
  DEFAULT_TICK_MATRIX,
  type AgendaState,
  type TableState,
  DEFAULT_LOGO_WALL,
  type LogoGroup,
  type LogoWallState,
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
  type ChartCommon,
  type NumberStyle,
} from "./components/index.ts";
export { fitScaleToData, resetScale, sameScale } from "./components/column/index.ts";
export {
  insertGanttRow,
  deleteGanttRow,
  moveGanttRow,
  resolveAnchors,
} from "./components/gantt.ts";
export { cellKey, setTableCell } from "./components/table.ts";
export {
  addSmartShape,
  fitToText,
  addProcessArrows,
  alignShapes,
  distributeShapes,
  sameSize,
  swapShapes,
  groupShapes,
  ungroupShape,
  rotateShape,
  flipShape,
  orderShape,
  fittingFontSize,
  sameFontSize,
  imageSize,
  addImage,
  recolorSvg,
  addIcon,
  type AlignEdge,
  type ImageOptions,
  type SmartShapeKind,
  type SmartShapeSpec,
} from "./shapes.ts";
export {
  saveSlides,
  setLocale,
  setNumberFormat,
  parseStyleFile,
  applyScheme,
  applyFields,
  insertGlyph,
  updateAgenda,
  ChartLibrary,
  GLYPHS,
  type ChartStyle,
} from "./deck-tools.ts";
export { roundFlexibly, roundTo, cagr } from "./numbers.ts";
export { cycleSymbol } from "./components/symbol.ts";
export {
  readCharts,
  updateChart,
  syncNativeEdits,
  type FoundChart,
} from "./insert.ts";
export { bubbleDrawOrder } from "./components/bubble.ts";
export { restoreLabel, setLabel, type LabelOverride } from "./components/labels.ts";
export type { SpecState, SpecKind, ChartSpec } from "./spec.ts";
export { chartSpecJsonSchema } from "./spec.ts";
export { CHART_CATALOG, type ChartCatalogEntry } from "./catalog.ts";
export { validateChartSpec, type ValidationResult } from "./validate.ts";
export {
  insertChart,
  sampleFree,
  type ChartBox,
  type InsertChartOptions,
  type PlacedChart,
} from "./insert.ts";
export {
  ChartDeck,
  ChartSlide,
  type AddChartOptions,
  type AddSlideOptions,
  type ChartSlot,
  type ConnectorAnchor,
  type DeckOptions,
  type SlideChromeOptions,
} from "./deck.ts";
export * from "./library.ts";
export { emit as emitScene } from "./chart/emit.ts";
export * from "./analytics-samples.ts";
