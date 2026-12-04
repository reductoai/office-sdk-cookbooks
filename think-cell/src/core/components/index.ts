import type { PptxComponent } from "@reductoai/pptx/components";
import { agendaComponent } from "./agenda.ts";
import { bubbleMatrixComponent } from "./bubble.ts";
import { connectorComponent } from "./connector.ts";
import { ganttComponent } from "./gantt.ts";
import { mekkoComponent } from "./mekko.ts";
import { pieComponent } from "./pie.ts";
import { processFlowComponent } from "./process-flow.ts";
import { sankeyComponent } from "./sankey.ts";
import { stackedColumnComponent } from "./stacked-column.ts";
import { symbolComponent } from "./symbol.ts";
import { tableComponent } from "./table.ts";
import { tornadoComponent } from "./tornado.ts";
import { waterfallComponent } from "./waterfall.ts";

export {
  DEFAULT_AGENDA,
  agendaComponent,
  agendaLines,
  type AgendaChapter,
  type AgendaState,
  type AgendaStyle,
} from "./agenda.ts";
export {
  DEFAULT_TABLE,
  autoKind,
  cellKey,
  checkState,
  harveyFraction,
  isCheckValue,
  isHarveyGlyph,
  resolveKind,
  type CellKind,
  tableComponent,
  type TableCellKind,
  type TableColumn,
  type TableState,
  type TableValue,
} from "./table.ts";
export {
  DEFAULT_BUBBLE_MATRIX,
  DEFAULT_SCATTER,
  bubbleMatrixComponent,
  type BubbleMatrixState,
  type BubblePoint,
  type QuadrantLabels,
} from "./bubble.ts";
export {
  DEFAULT_GANTT,
  ganttComponent,
  type GanttRow,
  type GanttRowKind,
  type GanttState,
} from "./gantt.ts";
export { DEFAULT_MEKKO, mekkoComponent, type MekkoColumn, type MekkoState } from "./mekko.ts";
export {
  DEFAULT_PIE,
  pieComponent,
  pieFrame,
  placeSlices,
  renderPie,
  type PieOrder,
  type PieSlice,
  type PieState,
} from "./pie.ts";
export {
  DEFAULT_PROCESS_FLOW,
  duplicateRow,
  duplicateStep,
  fitProcessFlow,
  groupLanes,
  rowBoxes,
  type CellFill,
  type ProcessCell,
  processFlowComponent,
  processFlowFrame,
  renderProcessFlow,
  type ProcessFlowState,
  type ProcessGroup,
  type ProcessRow,
  type ProcessStep,
} from "./process-flow.ts";
export { DEFAULT_SANKEY, sankeyComponent, type SankeyLink, type SankeyState } from "./sankey.ts";
export {
  DEFAULT_AREA_CHART,
  DEFAULT_AREA_100_CHART,
  DEFAULT_COMBO_CHART,
  DEFAULT_FOOTBALL_FIELD,
  DEFAULT_LINE_CHART,
  DEFAULT_CLUSTERED_COLUMN,
  DEFAULT_STACKED_BAR,
  DEFAULT_STACKED_COLUMN,
  chartTitle,
  layoutOf,
  renderStackedColumn,
  sameScale,
  stackedColumnComponent,
  type CagrArrowSpec,
  type CategoryOrder,
  type ChartLayout,
  type ChartOrientation,
  type SegmentOrder,
  type LevelDiffArrowSpec,
  type StackedColumnCategory,
  type StackedColumnState,
} from "./stacked-column.ts";
export {
  DEFAULT_TORNADO,
  tornadoComponent,
  type TornadoRow,
  type TornadoState,
} from "./tornado.ts";
export {
  DEFAULT_WATERFALL,
  waterfallComponent,
  type DiffArrow,
  type WaterfallColumn,
  type WaterfallState,
} from "./waterfall.ts";
export {
  DEFAULT_CHECKBOX,
  SYMBOL_SIZE,
  DEFAULT_HARVEY_BALL,
  symbolComponent,
  type CheckMark,
  type SymbolKind,
  type SymbolState,
} from "./symbol.ts";
export {
  CONNECTOR_PAD,
  DEFAULT_CONNECTOR,
  connectPoints,
  connectorBox,
  connectorComponent,
  connectorPath,
  type ConnectorArrows,
  type ConnectorDash,
  type ConnectorEnd,
  type ConnectorRoute,
  type ConnectorState,
} from "./connector.ts";
export {
  PALETTES,
  DEFAULT_NUMBER_FORMAT,
  withNumberFormat,
  type ChartCommon,
  type NumberFormat,
  type ConnectPoint,
  type Datasheet,
  type PaletteKey,
  type SheetRange,
} from "./shared.ts";
export {
  addCagrArrow,
  addCheckbox,
  addHarveyBall,
  addManagedLegend,
  addPillLabel,
  addStepDiffArrow,
  addValueLine,
  niceCeiling,
  type LegendItem,
} from "./primitives.ts";

/** Every chart and element definition, headless; `src/editor/components.ts` adds the editor views. */
export const CHART_COMPONENTS: readonly PptxComponent<any>[] = [
  stackedColumnComponent,
  waterfallComponent,
  mekkoComponent,
  ganttComponent,
  tornadoComponent,
  bubbleMatrixComponent,
  sankeyComponent,
  tableComponent,
  agendaComponent,
  processFlowComponent,
  pieComponent,
  symbolComponent,
  connectorComponent,
];
export {
  niceTicks,
  type ErrorBarSpec,
  type LineStyle,
  type MarkerShape,
  type PointLabels,
  type SeriesSpec,
  type UnitFormat,
} from "./lines.ts";
