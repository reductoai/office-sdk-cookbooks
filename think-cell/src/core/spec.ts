import type {
  AgendaState,
  BubbleMatrixState,
  ChartCommon,
  GanttState,
  MekkoState,
  PieState,
  ProcessFlowState,
  SankeyState,
  StackedColumnState,
  SymbolState,
  TableState,
  TornadoState,
  WaterfallState,
} from "./components/index.ts";

/** Any of a kind's fields over its defaults, with the ones that carry its data required. */
type StateOf<S, R extends keyof S> = Partial<S> & Pick<S, R> & ChartCommon;

/** Discriminated union of all think-cell chart specs accepted by the programmatic agent API. */
export type ThinkCellChartSpec =
  | { kind: "stackedColumn"; state: StateOf<StackedColumnState, "series" | "columns"> }
  | { kind: "waterfall"; state: StateOf<WaterfallState, "series" | "columns"> }
  | { kind: "mekko"; state: StateOf<MekkoState, "series" | "columns"> }
  | { kind: "gantt"; state: StateOf<GanttState, "rows"> }
  | { kind: "tornado"; state: StateOf<TornadoState, "rows"> }
  | { kind: "bubble"; state: StateOf<BubbleMatrixState, "points"> }
  | { kind: "sankey"; state: StateOf<SankeyState, "links"> }
  | { kind: "table"; state: StateOf<TableState, "columns" | "rows"> }
  | { kind: "agenda"; state: StateOf<AgendaState, "chapters"> }
  | { kind: "processFlow"; state: StateOf<ProcessFlowState, "steps"> }
  | { kind: "pie"; state: StateOf<PieState, "slices"> }
  | { kind: "symbol"; state: StateOf<SymbolState, "kind"> };

export type ThinkCellChartKind = ThinkCellChartSpec["kind"];

/** The state a spec of kind `K` takes. */
export type SpecState<K extends ThinkCellChartKind> = Extract<
  ThinkCellChartSpec,
  { kind: K }
>["state"];
