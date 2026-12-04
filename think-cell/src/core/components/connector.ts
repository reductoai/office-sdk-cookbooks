import type { PptxComponent } from "@reductoai/pptx/components";
import { ganttPoints } from "./gantt.ts";
import { mekkoPoints } from "./mekko.ts";
import { piePoints } from "./pie.ts";
import { chartFallback, boxPoints, type ConnectPoint, type Pt } from "./shared.ts";
import { columnChartPoints } from "./stacked-column.ts";
import { waterfallPoints } from "./waterfall.ts";

/** One end of a connector: an element's component id and one of its connect points. */
export type ConnectorEnd = { element: string; point: string };

/** Straight, or one right angle that leaves the start across or down first. */
export type ConnectorRoute = "straight" | "horizontal" | "vertical";

export type ConnectorArrows = "none" | "end" | "both";

export type ConnectorDash = "solid" | "dash" | "dot";

/** think-cell's universal connector: a line between connect points of any two elements, on one slide. */
export type ConnectorState = {
  widthPt: number;
  heightPt: number;
  from: ConnectorEnd;
  to: ConnectorEnd;
  route: ConnectorRoute;
  arrows: ConnectorArrows;
  dash: ConnectorDash;
  color: string;
  weight: number;
  /** The ends in the connector's own points; the sync moves them when an element moves or changes. */
  a: Pt;
  b: Pt;
};

/** Room around the ends so an arrowhead or a flat line still has a box. */
export const CONNECTOR_PAD = 6;

export const DEFAULT_CONNECTOR: ConnectorState = {
  widthPt: 100 + 2 * CONNECTOR_PAD,
  heightPt: 2 * CONNECTOR_PAD,
  from: { element: "", point: "box:r" },
  to: { element: "", point: "box:l" },
  route: "straight",
  arrows: "none",
  dash: "solid",
  color: "#595959",
  weight: 0.75,
  a: { x: CONNECTOR_PAD, y: CONNECTOR_PAD },
  b: { x: 100 + CONNECTOR_PAD, y: CONNECTOR_PAD },
};

/** Every point a connector can attach to on an element of `type`, in the element's own points. */
const OWN_POINTS: Record<string, (state: never) => ConnectPoint[]> = {
  "reducto.stackedColumn": columnChartPoints,
  "reducto.pie": piePoints,
  "reducto.mekko": mekkoPoints,
  "reducto.waterfall": waterfallPoints,
  "reducto.gantt": ganttPoints,
};

export function connectPoints(type: string, state: unknown): ConnectPoint[] {
  const size = state as { widthPt?: number; heightPt?: number };
  const own = OWN_POINTS[type]?.(state as never) ?? [];
  return [...own, ...boxPoints(size.widthPt ?? 0, size.heightPt ?? 0)];
}

/** The connector's slide box and its ends inside it, for ends at slide points `p` and `q`. */
export function connectorBox(p: Pt, q: Pt) {
  const left = Math.min(p.x, q.x) - CONNECTOR_PAD;
  const top = Math.min(p.y, q.y) - CONNECTOR_PAD;
  return {
    left,
    top,
    widthPt: Math.abs(q.x - p.x) + 2 * CONNECTOR_PAD,
    heightPt: Math.abs(q.y - p.y) + 2 * CONNECTOR_PAD,
    a: { x: p.x - left, y: p.y - top },
    b: { x: q.x - left, y: q.y - top },
  };
}

/** The path's corners, start to end. */
export function connectorPath(s: Pick<ConnectorState, "a" | "b" | "route">): Pt[] {
  const { a, b } = s;
  if (s.route === "horizontal") return [a, { x: b.x, y: a.y }, b];
  if (s.route === "vertical") return [a, { x: a.x, y: b.y }, b];
  return [a, b];
}

export const connectorComponent: PptxComponent<ConnectorState> = {
  type: "reducto.connector",
  fallback: (state) =>
    chartFallback(state, (slide) => {
      const frame = slide.shapes.addGeometricShape("Rectangle", {
        left: 0,
        top: 0,
        width: state.widthPt,
        height: state.heightPt,
      });
      frame.fill.clear();
      frame.lineFormat.visible = false;
      const [start, ...rest] = connectorPath(state);
      const fb = slide.shapes.buildFreeform("Corner", start!.x, start!.y);
      for (const p of rest) fb.addNodes("Line", "Corner", p.x, p.y);
      const line = fb.convertToShape();
      line.fill.clear();
      const lf = line.lineFormat;
      lf.color = state.color;
      lf.weight = state.weight;
      if (state.dash !== "solid") lf.presetDash = state.dash;
      if (state.arrows !== "none") lf.endArrowheadStyle = "Triangle";
      if (state.arrows === "both") lf.beginArrowheadStyle = "Triangle";
    }),
};
