// The box layout: guides docked on four sides, the plot in the middle, solved to a fixed point because guide
// sizes depend on the plot (tick labels depend on the scale, the scale on the plot length).
import { rectAt, type Rect } from "./geom.ts";

export type Side = "left" | "right" | "top" | "bottom";

export type Guide = {
  side: Side;
  /** Guides on a side stack outward by layer (low first); guides sharing a layer take the larger size. */
  layer?: number;
  /** Thickness away from the plot, including its own spacing, for a given plot. */
  size: (plot: Rect) => number;
  /** How far it reaches past the plot's ends along its side, [start, end], e.g. half an end tick label. */
  overhang?: (plot: Rect) => [number, number];
};

/** Where each guide landed: its band beside the plot, as long as the plot's side. */
export type Docked = { plot: Rect; slots: Rect[] };

const TOLERANCE = 0.01;
/** Sizes settle in two or three rounds; the bound only stops a slow creep. */
export const MAX_ROUNDS = 32;

/**
 * Docks guides around the plot. Each side's margin only grows from round to round, so the solve cannot oscillate
 * (tick labels thinning out on a smaller plot would otherwise flip it back) and ends with every guide fitting.
 */
export function dock(box: Rect, guides: Guide[], gap: number): Docked {
  let plot = box;
  const margin: Record<Side, number> = { left: 0, right: 0, top: 0, bottom: 0 };
  let out: Docked = { plot, slots: guides.map(() => box) };
  for (let round = 0; round < MAX_ROUNDS; round++) {
    const sizes = guides.map((g) => Math.max(0, g.size(plot)));
    const offsets: number[] = [];
    const edge: Record<Side, number> = { left: 0, right: 0, top: 0, bottom: 0 };
    for (const side of ["left", "right", "top", "bottom"] as const) {
      const layers = [...new Set(guides.filter((g) => g.side === side).map((g) => g.layer ?? 0))].sort(
        (a, b) => a - b,
      );
      let at = 0;
      for (const layer of layers) {
        const members = guides.flatMap((g, i) => (g.side === side && (g.layer ?? 0) === layer ? [i] : []));
        const thick = Math.max(...members.map((i) => sizes[i]!));
        if (thick <= 0) continue;
        if (at > 0) at += gap;
        for (const i of members) offsets[i] = at;
        at += thick;
      }
      edge[side] = at;
    }
    guides.forEach((g, i) => {
      const [a, b] = g.overhang?.(plot) ?? [0, 0];
      if (g.side === "top" || g.side === "bottom") {
        edge.left = Math.max(edge.left, a);
        edge.right = Math.max(edge.right, b);
      } else {
        edge.top = Math.max(edge.top, a);
        edge.bottom = Math.max(edge.bottom, b);
      }
      offsets[i] ??= 0;
    });
    let grew = 0;
    for (const side of ["left", "right", "top", "bottom"] as const) {
      grew = Math.max(grew, edge[side] - margin[side]);
      edge[side] = margin[side] = Math.max(margin[side], edge[side]);
    }
    const next = rectAt(
      box.left + edge.left,
      box.top + edge.top,
      Math.max(1, box.width - edge.left - edge.right),
      Math.max(1, box.height - edge.top - edge.bottom),
    );
    const slots = guides.map((g, i) => {
      const o = offsets[i]!;
      const s = sizes[i]!;
      if (g.side === "left") return rectAt(next.left - o - s, next.top, s, next.height);
      if (g.side === "right") return rectAt(next.left + next.width + o, next.top, s, next.height);
      if (g.side === "top") return rectAt(next.left, next.top - o - s, next.width, s);
      return rectAt(next.left, next.top + next.height + o, next.width, s);
    });
    out = { plot: next, slots };
    plot = next;
    if (grew < TOLERANCE && round > 0) break;
  }
  return out;
}

/** A row or column sized from its content: never under `min`, `want` when there is room, plus a `grow` share of the rest. */
export type Track = { min: number; want: number; grow?: number };

const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);

/**
 * Sizes tracks into `room`. When the wants fit, the spare room goes to the tracks by `grow` (and stays unused when
 * none grows). When they do not, each keeps its min and the rest is shared max-min fairly over the slacks (want - min):
 * a track wanting little keeps it all, the large ones split what is left. Under the mins all scale down, so a caller
 * that needs every min checks `fitsTracks` first.
 */
export function tracks(ts: Track[], room: number): number[] {
  const want = sum(ts.map((t) => t.want));
  const min = sum(ts.map((t) => t.min));
  if (want <= room) {
    const g = sum(ts.map((t) => t.grow ?? 0));
    return ts.map((t) => t.want + (g > 0 ? ((room - want) * (t.grow ?? 0)) / g : 0));
  }
  if (min >= room) return ts.map((t) => (min > 0 ? (t.min * room) / min : room / ts.length));
  const slack = ts.map((t) => Math.max(0, t.want - t.min));
  const share = slack.map(() => 0);
  let left = room - min;
  const order = slack.map((_s, i) => i).sort((i, j) => slack[i]! - slack[j]!);
  order.forEach((i, n) => {
    share[i] = Math.min(slack[i]!, left / (order.length - n));
    left -= share[i]!;
  });
  return ts.map((t, i) => t.min + share[i]!);
}

/** Whether every track's min fits in `room`. */
export const fitsTracks = (ts: Track[], room: number) => sum(ts.map((t) => t.min)) <= room + TOLERANCE;

/** Where each of `sizes` starts when they are laid end to end from `start`, `gap` apart. */
export function offsets(sizes: number[], start = 0, gap = 0): number[] {
  let at = start;
  return sizes.map((s) => {
    const o = at;
    at += s + gap;
    return o;
  });
}

/** Something that grows with a scale factor k: it reaches `a * k + b` from where it is anchored. */
export type Reach = { a: number; b: number };

/** The largest k at which every reach fits in `room` (0 when even k = 0 does not fit). */
export function fitReach(reaches: Reach[], room: number): number {
  let k = Infinity;
  for (const { a, b } of reaches) {
    if (b > room) return 0;
    if (a > 0) k = Math.min(k, (room - b) / a);
  }
  return Number.isFinite(k) ? k : 0;
}

/** The largest k at which everything reaching back (`lo`) and forward (`hi`) from one anchor fits in `room` together. */
export const fitSpan = (lo: Reach[], hi: Reach[], room: number) =>
  fitReach(lo.flatMap((p) => hi.map((q) => ({ a: p.a + q.a, b: p.b + q.b }))), room);

/** How far the farthest of `reaches` gets at k. */
export const reachAt = (reaches: Reach[], k: number) => Math.max(0, ...reaches.map((r) => r.a * k + r.b));
