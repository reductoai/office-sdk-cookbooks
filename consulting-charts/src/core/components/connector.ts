import { SPACE } from "../chart/theme.ts";
import type { PptxComponent } from "@reductoai/pptx/components";
import { ganttPoints } from "./gantt.ts";
import { mekkoPoints } from "./mekko.ts";
import { piePoints } from "./pie.ts";
import { chartFallback, boxPoints, type ConnectPoint } from "./shared.ts";
import type { Pt } from "../chart/geom.ts";
import { columnChartPoints } from "./column/index.ts";
import { waterfallPoints } from "./waterfall.ts";
import { symbolPoints } from "./symbol.ts";

/** One end of a connector: an element's component id and one of its connect points. */
export type ConnectorEnd = { element: string; point: string };

/** Straight, or one right angle that leaves the start across or down first. */
export type ConnectorRoute = "straight" | "horizontal" | "vertical";

export type ConnectorArrows = "none" | "end" | "both";

export type ConnectorDash = "solid" | "dash" | "lgDash" | "dot";

/** A universal connector (0.25pt black long dash by default): a line between connect points of any two elements, on one slide. */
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

export const DEFAULT_CONNECTOR: ConnectorState = {
  widthPt: 100 + 2 * SPACE.connectorEnd,
  heightPt: 2 * SPACE.connectorEnd,
  from: { element: "", point: "box:r" },
  to: { element: "", point: "box:l" },
  route: "straight",
  arrows: "none",
  dash: "lgDash",
  color: "#000000",
  weight: 0.25,
  a: { x: SPACE.connectorEnd, y: SPACE.connectorEnd },
  b: { x: 100 + SPACE.connectorEnd, y: SPACE.connectorEnd },
};

/** Every point a connector can attach to on an element of `type`, in the element's own points. */
const OWN_POINTS: Record<string, (state: never) => ConnectPoint[]> = {
  "reducto.stackedColumn": columnChartPoints,
  "reducto.pie": piePoints,
  "reducto.mekko": mekkoPoints,
  "reducto.waterfall": waterfallPoints,
  "reducto.gantt": ganttPoints,
  "reducto.symbol": symbolPoints,
};

export function connectPoints(type: string, state: unknown): ConnectPoint[] {
  const size = state as { widthPt?: number; heightPt?: number };
  const own = OWN_POINTS[type]?.(state as never) ?? [];
  // An element's own point wins over a frame point of the same id.
  const ids = new Set(own.map((p) => p.id));
  return [...own, ...boxPoints(size.widthPt ?? 0, size.heightPt ?? 0).filter((p) => !ids.has(p.id))];
}

/** The connector's slide box and its ends inside it, for ends at slide points `p` and `q`. */
export function connectorBox(p: Pt, q: Pt) {
  const left = Math.min(p.x, q.x) - SPACE.connectorEnd;
  const top = Math.min(p.y, q.y) - SPACE.connectorEnd;
  return {
    left,
    top,
    widthPt: Math.abs(q.x - p.x) + 2 * SPACE.connectorEnd,
    heightPt: Math.abs(q.y - p.y) + 2 * SPACE.connectorEnd,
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
