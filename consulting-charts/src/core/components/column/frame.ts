// A column chart's orientation and laid-out geometry, shared by its labels, decorations and data table.
import { type Pt, type Rect, type Scale, band, bottom, rectAt, right } from "../../chart/index.ts";
import type { ColumnData, Seg } from "./data.ts";

export type Side = "above" | "below" | "left" | "right";

/** The orientation: where the value axis runs and which way a positive value grows. u runs along the categories, p along the values. */
export function orient(bar: boolean) {
  return {
    bar,
    /** The value axis's low edge of a plot, and the direction values grow from it. */
    edge: (p: Rect) => (bar ? p.left : bottom(p)),
    sign: bar ? 1 : -1,
    len: (p: Rect) => (bar ? p.width : p.height),
    bandsOf: (p: Rect, n: number, inner: number) => (bar ? band(n, p.top, bottom(p), inner) : band(n, p.left, right(p), inner)),
    /** A box from u0..u1 along the categories and p0..p1 along the values. */
    box: (u0: number, u1: number, p0: number, p1: number): Rect =>
      bar ? rectAt(Math.min(p0, p1), u0, Math.abs(p1 - p0), u1 - u0) : rectAt(u0, Math.min(p0, p1), u1 - u0, Math.abs(p1 - p0)),
    pt: (u: number, p: number): Pt => (bar ? { x: p, y: u } : { x: u, y: p }),
    /** The side a label stands beyond a bar's end, for a value of this sign. */
    out: (v: number): Side => (bar ? (v < 0 ? "left" : "right") : v < 0 ? "below" : "above"),
    across: (bar ? ["below", "above"] : ["right", "left"]) as Side[],
    /** A label's extent along the value axis. */
    extent: (m: { width: number; height: number }) => (bar ? m.width : m.height),
  };
}

export type Orient = ReturnType<typeof orient>;
export type Bands = ReturnType<typeof band>;

/** A column chart after docking: its plot, bands and value scale. */
export type Laid = {
  D: ColumnData;
  O: Orient;
  fs: number;
  frame: Rect;
  plot: Rect;
  b: Bands;
  s: Scale;
  segBox: (sg: Seg) => Rect;
  colBox: (ci: number) => Rect;
};

export const segKey = (sg: Seg) => `s${sg.si}c${sg.ci}`;
