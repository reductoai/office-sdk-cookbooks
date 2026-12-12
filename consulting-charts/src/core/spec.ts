import { HeatmapState, BumpState, SmallMultiplesState, BoxPlotState, FunnelState, TreemapState } from "./analytics.ts";
import * as z from "zod";
import { AgendaState } from "./components/agenda.ts";
import { BubbleMatrixState } from "./components/bubble.ts";
import { StackedColumnState } from "./components/column-state.ts";
import { GanttState } from "./components/gantt.ts";
import { LogoWallState } from "./components/logo-wall.ts";
import { MekkoState } from "./components/mekko.ts";
import { PieState } from "./components/pie.ts";
import { ProcessFlowState } from "./components/process-flow.ts";
import { SankeyState } from "./components/sankey.ts";
import { ChartCommon } from "./components/shared.ts";
import { SymbolState } from "./components/symbol.ts";
import { TableState } from "./components/table.ts";
import { TornadoState } from "./components/tornado.ts";
import { WaterfallState } from "./components/waterfall.ts";

/** A kind's spec: its state's fields, all optional, with the common ones. */
const spec = <K extends string, T extends z.core.$ZodShape>(kind: K, state: z.ZodObject<T>) =>
  z.strictObject({ kind: z.literal(kind), state: state.extend(ChartCommon.shape) });

/** A kind's state in a spec: every field optional but its data lists, each with at least its count of entries. */
function filled<T extends z.core.$ZodShape, F extends keyof T & string>(
  state: z.ZodObject<T>,
  least: Record<F, number>,
) {
  const lists = Object.entries<number>(least).map(([f, n]) => [
    f,
    (state.shape[f] as z.ZodArray).min(n),
  ]);
  return state.partial().extend(Object.fromEntries(lists) as unknown as Pick<T, F>);
}

/** Discriminated union of all chart specs accepted by the programmatic agent API. */
export const ChartSpec = z.discriminatedUnion("kind", [
  spec("stackedColumn", filled(StackedColumnState, { series: 1, columns: 1 })),
  spec("waterfall", filled(WaterfallState, { series: 1, columns: 2 })),
  spec("mekko", filled(MekkoState, { series: 1, columns: 1 })),
  spec("gantt", filled(GanttState, { rows: 1 })),
  spec("tornado", filled(TornadoState, { rows: 1 })),
  spec("bubble", filled(BubbleMatrixState, { points: 1 })),
  spec("sankey", filled(SankeyState, { links: 1 })),
  spec("table", filled(TableState, { columns: 1, rows: 1 })),
  spec("logoWall", filled(LogoWallState, { groups: 1 })),
  spec("agenda", filled(AgendaState, { chapters: 1 })),
  spec("processFlow", filled(ProcessFlowState, { steps: 1 })),
  spec("pie", filled(PieState, { slices: 1 })),
  spec("heatmap", filled(HeatmapState, { rows: 1, columns: 1 })),
  spec("bump", filled(BumpState, { rows: 1, columns: 2 })),
  spec("smallMultiples", filled(SmallMultiplesState, { rows: 1, columns: 1 })),
  spec("boxPlot", filled(BoxPlotState, { rows: 1 })),
  spec("funnel", filled(FunnelState, { items: 1 })),
  spec("treemap", filled(TreemapState, { items: 1 })),
  spec("symbol", SymbolState.partial().required({ kind: true })),
]);
export type ChartSpec = z.infer<typeof ChartSpec>;

export type SpecKind = ChartSpec["kind"];

/** The state a spec of kind `K` takes. */
export type SpecState<K extends SpecKind> = Extract<ChartSpec, { kind: K }>["state"];

/** Every chart kind, in the order of the union. */
export const SPEC_KINDS = ChartSpec.options.map((o) => o.shape.kind.value);

/** The JSON Schema of a chart spec, for agents that write specs as JSON. */
export const chartSpecJsonSchema = () => z.toJSONSchema(ChartSpec);
