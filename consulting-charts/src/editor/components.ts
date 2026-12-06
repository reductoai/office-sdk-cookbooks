import type { EditorComponent } from "@reductoai/pptx-editor";
import type { PptxComponent } from "@reductoai/pptx/components";
import {
  CHART_COMPONENTS,
  chartTitle,
  processFlowFrame,
  type ProcessFlowState,
  type StackedColumnState,
  type SymbolState,
} from "../core/components/index.ts";
import { mountResizable, mountSelectionBadge } from "./mount.ts";

type Mount = NonNullable<EditorComponent<any>["mount"]>;

/** The editor view each component type mounts over its PowerPoint fallback. */
const MOUNTS: Record<string, Mount> = {
  "reducto.stackedColumn": (el, ctx) =>
    mountResizable<StackedColumnState>(chartTitle(ctx.state))(el, ctx),
  "reducto.waterfall": mountResizable("Stacked Waterfall"),
  "reducto.mekko": mountResizable("Marimekko"),
  "reducto.gantt": mountResizable("Gantt Timeline"),
  "reducto.tornado": mountResizable("Tornado / Butterfly"),
  "reducto.bubble": mountResizable("Bubble 2×2 Matrix"),
  "reducto.sankey": mountResizable("Sankey Flow"),
  "reducto.table": mountResizable("Table"),
  "reducto.logo-wall": mountResizable("Logo wall"),
  "reducto.agenda": mountResizable("Agenda"),
  "reducto.processFlow": mountResizable(
    "Process Flow",
    (s: ProcessFlowState) => processFlowFrame(s).bottom,
  ),
  "reducto.pie": mountResizable("Pie / Doughnut"),
  "reducto.symbol": (el, ctx) =>
    mountResizable<SymbolState>(ctx.state.kind === "check" ? "Checkbox" : "Harvey Ball")(el, ctx),
  "reducto.connector": mountSelectionBadge("Connector"),
};

/** An editor component: the headless definition plus its view. */
export function editorComponent<S>(def: PptxComponent<S>): EditorComponent<S> {
  const mount = MOUNTS[def.type];
  if (!mount) throw new Error(`no editor view for ${def.type}`);
  return { ...def, mount };
}

export const EDITOR_COMPONENTS: readonly EditorComponent<any>[] =
  CHART_COMPONENTS.map(editorComponent);
