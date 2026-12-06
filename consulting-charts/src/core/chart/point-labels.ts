// Point labels by RADIAL-LNS (the "fast" preset; a port of the owner's research, sclp-autoresearch,
// alg_2026_final.hpp). Each label's centre moves out along a fan of rays from its point and takes the nearest free
// spot (free intervals along each ray, cut by everything in the way); labels left out evict the labels in their way
// along ejection chains, rolled back when a chain fails; then each leader is pulled in.
//
// The problem: every point gets a box that touches its marker or sits further out on a straight leader; no box
// covers another box, a marker, a leader or a hard obstacle, no leader crosses one, and all boxes stay inside the
// frame. Most labels placed first, then the fewest boxes over soft obstacles, then the shortest distances to their
// points.
import {
  type Disc,
  type Pt,
  type Rect,
  type Segment,
  type Shape as AnyShape,
  bottom,
  contains,
  nearestIn,
  rectAt,
  rectsMeet,
  right,
  segmentMeetsDisc,
  segmentsCross,
} from "./geom.ts";
import { EPS } from "./scale.ts";

export type PointLabel = {
  /** The point's marker: a disc, of radius 0 for a bare point. */
  at: Disc;
  width: number;
  height: number;
  /** Obstacles with this key are the label's own: its box keeps off them, its leader may cross them. */
  key?: string;
};

/** Something labels keep off. Hard: no box or leader meets it. Soft: a box covers it only when no clear spot is left. */
/** What the rays test against: a filled polygon comes in as its edges. */
type Shape = Exclude<AnyShape, { kind: "polygon" }>;
export type Blocker = { shape: Shape; hard: boolean; key?: string };

export type PointPlacement = { box: Rect; leader?: Segment; soft: boolean };

/** Search budgets (the fast preset by default) and the solver's length scale. */
export type PointLabelOptions = {
  /** Rays per point. */
  rays: number;
  /** Rounds of ejection over the labels still left out. */
  passes: number;
  /** Labels a chain may re-place by evicting others before it gives up. */
  chainSteps: number;
  /** Evicted labels a chain may hold waiting at once. */
  queue: number;
  /** Ejection chains tried per left-out label. */
  branch: number;
  /** Rounds of leader pull-in. */
  compaction: number;
  /** Rays sampled for ejection spots. */
  ejectRays: number;
  /** Labels with the longest leaders that compaction tries to swap with a blocker, and spots tried for each. */
  swaps: number;
  swapTries: number;
  /** Polish: directions tried either side of a label's ray, and halvings of the distance on each. */
  turns: number;
  halvings: number;
  /** Gap between a box and its marker past which a leader is drawn, in points. */
  leaderAfter: number;
  /** Space kept between boxes, across and down, in points; markers and hard areas keep half of it plus their own half. */
  pad: { x: number; y: number };
  /** The length every distance in the search scales with, in points (default: the median label height). */
  unit?: number;
};

const RADIAL_FAST: PointLabelOptions = {
  rays: 128,
  passes: 3,
  chainSteps: 14,
  queue: 5,
  branch: 4,
  compaction: 3,
  ejectRays: 64,
  swaps: 40,
  swapTries: 10,
  turns: 3,
  halvings: 7,
  pad: { x: 0, y: 0 },
  leaderAfter: 0,
};

/** Search shape, in units of `unit` (the C++ values over its 12 pt label height). */
const TUNE = {
  /** Clearance kept between things that must not meet, so the exact checks agree with the ray search. */
  clear: 1e-4,
  /** Neighbourhood of the density that orders the labels (most crowded first). */
  sigma: 3.75,
  /** Softens the push of near neighbours on a point's outward direction. */
  soften: 0.83,
  /** How much the first pass prefers rays pointing away from the crowd. */
  outward: 1 / 6,
  /** Ejection tries a spot this far beyond a ray's first free one, for room to grow into. */
  reach: 2,
  /** Ejection spots on one ray closer than this are the same spot. */
  distinct: 1 / 6,
  /** Compaction swaps and polishes only leaders longer than this, for gains larger than it. */
  settle: 1 / 24,
};
/** Ejection chains: how many labels one step may evict, for how many steps, and how much each eviction makes a label costlier to evict again. */
const CHAIN = { wide: 2, wideSteps: 4, history: 0.15 };
/** Weight of the distance from point to box centre: only breaks ties between spots with equal gaps. */
const TIE = 1e-3;
/**
 * The free part of a ray: sorted disjoint intervals [a0, b0), [a1, b1), ... as ends in `at[0..len)`, cut in place;
 * `spare` is the buffer the next cut writes into.
 */
class FreeSet {
  at = new Float64Array(16);
  spare = new Float64Array(16);
  len = 0;
  load(src: Float64Array, from: number, to: number) {
    if (this.at.length < to - from) [this.at, this.spare] = [new Float64Array(2 * (to - from)), new Float64Array(2 * (to - from))];
    for (let k = from; k < to; k++) this.at[k - from] = src[k]!;
    this.len = to - from;
  }
  /** Removes [a, b) from the set. */
  cut(a: number, b: number) {
    const s = this.at;
    const n = this.len;
    if (!(a < b) || !n || b <= s[0]! || a >= s[n - 1]!) return;
    if (this.spare.length < n + 2) this.spare = new Float64Array(2 * n + 2);
    const o = this.spare;
    let m = 0;
    for (let k = 0; k < n; k += 2) {
      const p = s[k]!;
      const q = s[k + 1]!;
      if (q <= a || p >= b) (o[m++] = p), (o[m++] = q);
      else {
        if (p < a) (o[m++] = p), (o[m++] = a);
        if (q > b) (o[m++] = b), (o[m++] = q);
      }
    }
    this.spare = s;
    this.at = o;
    this.len = m;
  }
  /** The free set's first point; Infinity when empty. */
  first() {
    return this.len ? this.at[0]! : Infinity;
  }
  /** The free set's last point; -Infinity when empty. */
  last() {
    return this.len ? this.at[this.len - 1]! : -Infinity;
  }
}

// The ray tests below return whether the ray meets the shape and leave the span of t in T0, T1: no allocation.
let T0 = 0;
let T1 = 0;

/** Narrows [T0, T1] so that o + t d lies strictly between lo and hi; false when nothing is left. */
function slab(o: number, d: number, lo: number, hi: number): boolean {
  if (!(lo < hi)) return false;
  if (Math.abs(d) < EPS) return o > lo && o < hi;
  const a = (lo - o) / d;
  const b = (hi - o) / d;
  T0 = Math.max(T0, Math.min(a, b));
  T1 = Math.min(T1, Math.max(a, b));
  return T0 < T1;
}

/** Where p + t d is inside the box [x0, x1] x [y0, y1]. */
function rayRect(px: number, py: number, dx: number, dy: number, x0: number, y0: number, x1: number, y1: number): boolean {
  T0 = -Infinity;
  T1 = Infinity;
  return slab(px, dx, x0, x1) && slab(py, dy, y0, y1);
}

/** Where p + t d is inside a disc (d of unit length). */
function rayDisc(px: number, py: number, dx: number, dy: number, cx: number, cy: number, r: number): boolean {
  const fx = px - cx;
  const fy = py - cy;
  const b = fx * dx + fy * dy;
  const q = b * b - (fx * fx + fy * fy - r * r);
  if (q <= 0) return false;
  T0 = -b - Math.sqrt(q);
  T1 = -b + Math.sqrt(q);
  return true;
}

/** Where a box of half sizes hw x hh centred at p + t d meets the segment ab: the ray against their Minkowski sum. */
function raySegBox(px: number, py: number, dx: number, dy: number, ax: number, ay: number, bx: number, by: number, hw: number, hh: number): boolean {
  if (!rayRect(px, py, dx, dy, Math.min(ax, bx) - hw, Math.min(ay, by) - hh, Math.max(ax, bx) + hw, Math.max(ay, by) + hh)) return false;
  const nx = ay - by;
  const ny = bx - ax;
  if (Math.hypot(nx, ny) < EPS) return true;
  const rad = Math.abs(nx) * hw + Math.abs(ny) * hh;
  return slab((px - ax) * nx + (py - ay) * ny, dx * nx + dy * ny, -rad, rad);
}

/** The first t >= from where p + t d crosses the segment ab; Infinity when it misses. */
function raySegHit(px: number, py: number, dx: number, dy: number, ax: number, ay: number, bx: number, by: number, from: number): number {
  const sx = bx - ax;
  const sy = by - ay;
  const den = dx * sy - dy * sx;
  if (Math.abs(den) < EPS) return Infinity;
  const t = ((ax - px) * sy - (ay - py) * sx) / den;
  const u = ((ax - px) * dy - (ay - py) * dx) / den;
  return t >= from && u >= 0 && u <= 1 ? t : Infinity;
}

/** Where a box of half sizes hw x hh centred at p + t d meets a shape. */
function boxHit(s: Shape, p: Pt, d: Pt, hw: number, hh: number): boolean {
  if (s.kind === "rect") {
    const r = s.rect;
    return rayRect(p.x, p.y, d.x, d.y, r.left - hw, r.top - hh, r.left + r.width + hw, r.top + r.height + hh);
  }
  if (s.kind === "segment") {
    const [a, b] = s.seg;
    return raySegBox(p.x, p.y, d.x, d.y, a.x, a.y, b.x, b.y, hw, hh);
  }
  return rayRounded(p.x, p.y, d.x, d.y, s.disc.x, s.disc.y, hw, hh, s.disc.r);
}

/**
 * Where p + t d is inside the box of half sizes hw x hh at (x, y) grown by r (a rounded box). The ray enters and leaves
 * through the bounding box; where that is in a corner square, through the corner's disc, and missing that disc means
 * missing the shape (the shape is convex and the disc covers the corner square's inner edges).
 */
function rayRounded(px: number, py: number, dx: number, dy: number, x: number, y: number, hw: number, hh: number, r: number): boolean {
  // Misses when the centre lies farther from the ray's line than the shape reaches across it.
  if (Math.abs((x - px) * dy - (y - py) * dx) >= r + hw * Math.abs(dy) + hh * Math.abs(dx)) return false;
  if (!rayRect(px, py, dx, dy, x - hw - r, y - hh - r, x + hw + r, y + hh + r)) return false;
  let lo = T0;
  let hi = T1;
  let qx = px + dx * lo - x;
  let qy = py + dy * lo - y;
  if (Math.abs(qx) > hw && Math.abs(qy) > hh) {
    if (!rayDisc(px, py, dx, dy, x + Math.sign(qx) * hw, y + Math.sign(qy) * hh, r)) return false;
    lo = T0;
  }
  qx = px + dx * hi - x;
  qy = py + dy * hi - y;
  if (Math.abs(qx) > hw && Math.abs(qy) > hh) {
    if (!rayDisc(px, py, dx, dy, x + Math.sign(qx) * hw, y + Math.sign(qy) * hh, r)) return false;
    hi = T1;
  }
  T0 = lo;
  T1 = hi;
  return lo < hi;
}

/** The first t >= from where p + t d is on a shape grown by m; Infinity when the ray misses it. */
function lineHit(s: Shape, p: Pt, d: Pt, from: number, m: number): number {
  if (s.kind === "segment") {
    const [a, b] = s.seg;
    return raySegHit(p.x, p.y, d.x, d.y, a.x, a.y, b.x, b.y, from);
  }
  return boxHit(s, p, d, m, m) && T1 > from ? Math.max(T0, from) : Infinity;
}

/** Whether the segment ab meets the box (left, top, width, height): `segmentMeetsRect` without allocating. */
function segBox(ax: number, ay: number, bx: number, by: number, l: number, t: number, w: number, h: number): boolean {
  if (!(Number.isFinite(ax) && Number.isFinite(ay) && Number.isFinite(bx) && Number.isFinite(by))) return false;
  const dx = bx - ax;
  const dy = by - ay;
  let t0 = 0;
  let t1 = 1;
  const clip = (p: number, q: number) => {
    if (p === 0) return q >= 0;
    if (p < 0) t0 = Math.max(t0, q / p);
    else t1 = Math.min(t1, q / p);
    return true;
  };
  if (!clip(-dx, ax - l) || !clip(dx, l + w - ax) || !clip(-dy, ay - t) || !clip(dy, t + h - ay)) return false;
  return !(t1 - t0 < 1e-9);
}

/** Whether a shape meets a box: `shapeMeetsRect` for the shapes the solver sees, without allocating. */
function meetsBox(s: Shape, b: Rect): boolean {
  if (s.kind === "rect") return rectsMeet(s.rect, b);
  if (s.kind === "segment") return segBox(s.seg[0].x, s.seg[0].y, s.seg[1].x, s.seg[1].y, b.left, b.top, b.width, b.height);
  const { x, y, r } = s.disc;
  return Math.hypot(Math.max(b.left, Math.min(x, b.left + b.width)) - x, Math.max(b.top, Math.min(y, b.top + b.height)) - y) < r;
}

/** Whether a shape meets a leader: `shapeMeetsSegment` for the shapes the solver sees. */
function meetsSegment(s: Shape, seg: Segment): boolean {
  if (s.kind === "rect") return segBox(seg[0].x, seg[0].y, seg[1].x, seg[1].y, s.rect.left, s.rect.top, s.rect.width, s.rect.height);
  if (s.kind === "segment") return segmentsCross(seg, s.seg);
  return segmentMeetsDisc(seg, s.disc);
}

/** A shape's bounding circle, to skip rays that cannot reach it. */
function circleOf(s: Shape): Disc {
  if (s.kind === "disc") return s.disc;
  if (s.kind === "rect") {
    const r = s.rect;
    return { x: r.left + r.width / 2, y: r.top + r.height / 2, r: Math.hypot(r.width, r.height) / 2 };
  }
  const [a, b] = s.seg;
  return { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2, r: Math.hypot(b.x - a.x, b.y - a.y) / 2 };
}

/** The distance from p to a shape: a lower bound on how far along any ray it can be met. */
function distTo(s: Shape, p: Pt): number {
  if (s.kind === "disc") return Math.hypot(s.disc.x - p.x, s.disc.y - p.y) - s.disc.r;
  if (s.kind === "rect") {
    const r = s.rect;
    return Math.hypot(Math.max(r.left - p.x, 0, p.x - r.left - r.width), Math.max(r.top - p.y, 0, p.y - r.top - r.height));
  }
  const [a, b] = s.seg;
  const ex = b.x - a.x;
  const ey = b.y - a.y;
  const len2 = ex * ex + ey * ey;
  const k = len2 > 0 ? Math.max(0, Math.min(1, ((p.x - a.x) * ex + (p.y - a.y) * ey) / len2)) : 0;
  return Math.hypot(a.x + k * ex - p.x, a.y + k * ey - p.y);
}

/** A circle around a spot's box and leader. */
function ringOf(p: { box: Rect; leader: Segment | null }): Disc {
  const b = p.box;
  let [x0, y0, x1, y1] = [b.left, b.top, right(b), bottom(b)];
  for (const q of p.leader ?? []) [x0, y0, x1, y1] = [Math.min(x0, q.x), Math.min(y0, q.y), Math.max(x1, q.x), Math.max(y1, q.y)];
  return { x: (x0 + x1) / 2, y: (y0 + y1) / 2, r: Math.hypot(x1 - x0, y1 - y0) / 2 };
}

const apart = (a: Disc, b: Disc) => (a.x - b.x) ** 2 + (a.y - b.y) ** 2 > (a.r + b.r) ** 2;

/** A label's spot: the ray (its index, -1 off the fixed rays), direction and distance of its centre, its box, its gap to the marker and its leader. */
type Pos = { ray: number; d: Pt; t: number; box: Rect; gap: number; leader: Segment | null; soft: number; score: number };
type Obs = Blocker & { owner: number; c: Disc };

/** Fewer soft crossings first, then the lower score. */
const better = (a: Pos, b: Pos) => a.soft - b.soft || a.score - b.score;

/**
 * Places a label for each point inside `frame`, clear of the obstacles, each other's boxes and leaders. Returns one
 * placement per label, null for a label left out. Deterministic: ties break on input order.
 */
export function placePoints(
  labels: PointLabel[],
  obstacles: Blocker[],
  frame: Rect,
  options: Partial<PointLabelOptions> = {},
): (PointPlacement | null)[] {
  const o = { ...RADIAL_FAST, ...options };
  // Padding: every box grows by half of it and every marker and area by the other half; boxes shrink back at the end.
  const [hx, hy] = [o.pad.x / 2, o.pad.y / 2];
  const hr = (hx + hy) / 2;
  const out = (r: Rect, k: number) => rectAt(r.left - k * hx, r.top - k * hy, r.width + 2 * k * hx, r.height + 2 * k * hy);
  const grow = (s: Shape): Shape =>
    s.kind === "disc" ? { kind: "disc", disc: { ...s.disc, r: s.disc.r + hr } } : s.kind === "rect" ? { kind: "rect", rect: out(s.rect, 1) } : s;
  if (hx > 0 || hy > 0)
    return solve(
      labels.map((l) => ({ ...l, at: { ...l.at, r: l.at.r + hr }, width: l.width + o.pad.x, height: l.height + o.pad.y })),
      obstacles.map((b) => ({ ...b, shape: grow(b.shape) })),
      out(frame, 1),
      o,
    ).map((p) => p && { ...p, box: out(p.box, -1) });
  return solve(labels, obstacles, frame, o);
}

function solve(labels: PointLabel[], obstacles: Blocker[], frame: Rect, o: PointLabelOptions): (PointPlacement | null)[] {
  const n = labels.length;
  const R = o.rays;
  const u = o.unit ?? labels.map((l) => l.height).sort((a, b) => a - b)[n >> 1] ?? 1;
  const m = TUNE.clear * u;
  const step = (2 * Math.PI) / R;
  const dirs = Array.from({ length: R }, (_x, j) => ({ x: Math.cos(j * step), y: Math.sin(j * step) }));
  const obs: Obs[] = [
    ...labels.map((l, i): Obs => ({ shape: { kind: "disc", disc: l.at }, hard: true, owner: i, c: l.at })),
    ...obstacles.map((b): Obs => ({ ...b, owner: -1, c: circleOf(b.shape) })),
  ];
  const owns = (i: number, b: Obs) => b.owner === i || (b.key !== undefined && b.key === labels[i]!.key);
  // Half sizes grown by the clearance, so spots found on rays keep clear of what they avoid.
  const hw = labels.map((l) => l.width / 2 + m);
  const hh = labels.map((l) => l.height / 2 + m);
  const reach = labels.map((_l, i) => Math.hypot(hw[i]!, hh[i]!));

  // Each point's density (crowded labels go first) and the direction away from its neighbours.
  const sigma2 = 2 * (TUNE.sigma * u) ** 2;
  const soften2 = (TUNE.soften * u) ** 2;
  const density = labels.map((a) => labels.reduce((s, b) => s + Math.exp(-((a.at.x - b.at.x) ** 2 + (a.at.y - b.at.y) ** 2) / sigma2), -1));
  const out = labels.map((a, i) => {
    let [vx, vy] = [0, 0];
    labels.forEach((b, k) => {
      const [dx, dy] = [a.at.x - b.at.x, a.at.y - b.at.y];
      if (k === i || dx * dx + dy * dy < EPS) return;
      vx += dx / (dx * dx + dy * dy + soften2);
      vy += dy / (dx * dx + dy * dy + soften2);
    });
    const len = Math.hypot(vx, vy);
    return len > EPS ? { x: vx / len, y: vy / len } : { x: 1, y: 0 };
  });

  const px = Float64Array.from(labels, (l) => l.at.x);
  const py = Float64Array.from(labels, (l) => l.at.y);
  const pr = Float64Array.from(labels, (l) => l.at.r);
  const dx = Float64Array.from(dirs, (d) => d.x);
  const dy = Float64Array.from(dirs, (d) => d.y);
  const hardSet = new FreeSet();
  const clearSet = new FreeSet();

  // The rays of label i that a circle can reach: rayLo..rayHi, mod R.
  let rayLo = 0;
  let rayHi = 0;
  const rayRange = (i: number, cx: number, cy: number, cr: number) => {
    const dist = Math.hypot(cx - px[i]!, cy - py[i]!);
    const rs = cr + reach[i]! + m;
    if (dist <= rs) return void ((rayLo = 0), (rayHi = R - 1));
    const mid = Math.atan2(cy - py[i]!, cx - px[i]!) / step;
    const half = Math.asin(rs / dist) / step + 1;
    rayLo = Math.floor(mid - half);
    rayHi = Math.ceil(mid + half);
  };

  /**
   * rayRange for a box (x0, y0)-(x1, y1): the rays along which label i's box (its half sizes include the clearance)
   * can meet it, which is the angle the box grown by those half sizes spans as seen from the point.
   */
  const rayRangeBox = (i: number, x0: number, y0: number, x1: number, y1: number) => {
    const gx = hw[i]!;
    const gy = hh[i]!;
    const [x, y] = [px[i]!, py[i]!];
    if (x > x0 - gx && x < x1 + gx && y > y0 - gy && y < y1 + gy) return void ((rayLo = 0), (rayHi = R - 1));
    const mid = Math.atan2((y0 + y1) / 2 - y, (x0 + x1) / 2 - x);
    let lo = 0;
    let hi = 0;
    for (const cx of [x0 - gx, x1 + gx])
      for (const cy of [y0 - gy, y1 + gy]) {
        let a = Math.atan2(cy - y, cx - x) - mid;
        a -= 2 * Math.PI * Math.round(a / (2 * Math.PI));
        lo = Math.min(lo, a);
        hi = Math.max(hi, a);
      }
    rayLo = Math.floor((mid + lo) / step) - 1;
    rayHi = Math.ceil((mid + hi) / step) + 1;
    if (rayHi - rayLo >= R) [rayLo, rayHi] = [0, R - 1];
  };
  /** The rays of label i that can meet an obstacle. */
  const obsRays = (i: number, b: Obs) => {
    const s = b.shape;
    if (s.kind === "rect") return rayRangeBox(i, s.rect.left, s.rect.top, right(s.rect), bottom(s.rect));
    if (s.kind === "segment") {
      const [a, c] = s.seg;
      return rayRangeBox(i, Math.min(a.x, c.x), Math.min(a.y, c.y), Math.max(a.x, c.x), Math.max(a.y, c.y));
    }
    const { x, y, r } = s.disc;
    rayRangeBox(i, x - r, y - r, x + r, y + r);
  };

  // The static free sets of every label along every ray, computed once: ray j of label i has its hard set at
  // baseIv[off[q]..off[q + 1]) with q = 2 (i R + j), its clear set at q + 1.
  const off = new Int32Array(2 * n * R + 1);
  const ends: number[] = [];
  const frameIv = new Float64Array(2);
  // Per label, all its rays at once: each ray's free sets, and whether the ray is done (no obstacle left can reach
  // what is free on it). Obstacles go nearest first, each only over the rays it can meet, so a ray sees the same
  // obstacles in the same order as if it were cut on its own, and the loop ends once every ray is done.
  const rayHard = dirs.map(() => new FreeSet());
  const rayClear = dirs.map(() => new FreeSet());
  const done = new Uint8Array(R);
  const obsOrder = obs.map((_b, k) => k);
  const obsDist = new Float64Array(obs.length);
  for (let i = 0; i < n; i++) {
    const p = labels[i]!.at;
    const far = reach[i]! + m;
    obs.forEach((b, k) => (obsDist[k] = distTo(b.shape, p)));
    obsOrder.sort((a, b) => obsDist[a]! - obsDist[b]! || a - b);
    let open = R;
    for (let j = 0; j < R; j++) {
      const d = dirs[j]!;
      const inFrame = rayRect(p.x, p.y, d.x, d.y, frame.left + hw[i]!, frame.top + hh[i]!, right(frame) - hw[i]!, bottom(frame) - hh[i]!) && T1 > 0;
      [frameIv[0], frameIv[1]] = [Math.max(0, T0), T1];
      rayHard[j]!.load(frameIv, 0, inFrame ? 2 : 0);
      rayClear[j]!.load(frameIv, 0, inFrame ? 2 : 0);
      done[j] = inFrame ? 0 : 1;
      if (!inFrame) open--;
    }
    // Minus each obstacle's Minkowski sum with the box, and past it where the leader would cross it.
    for (let e = 0; e < obsOrder.length && open > 0; e++) {
      const k = obsOrder[e]!;
      const b = obs[k]!;
      const hard = b.hard && !owns(i, b);
      obsRays(i, b);
      for (let r = rayLo; r <= Math.min(rayHi, rayLo + R - 1); r++) {
        const j = ((r % R) + R) % R;
        if (done[j]) continue;
        const hs = rayHard[j]!;
        const cs = rayClear[j]!;
        // One farther than the box can reach from the ray's last free spot touches nothing on it, nor will any after.
        if (obsDist[k]! > hs.last() + far) {
          done[j] = 1;
          open--;
          continue;
        }
        const d = dirs[j]!;
        // A ray whose box misses the obstacle cannot have its leader cross it either.
        if (!boxHit(b.shape, p, d, hw[i]!, hh[i]!)) continue;
        cs.cut(T0, T1);
        if (b.hard) hs.cut(T0, T1);
        if (!hard) continue;
        const t = lineHit(b.shape, p, d, p.r, m);
        hs.cut(t, Infinity);
        cs.cut(t, Infinity);
        if (!hs.len) (done[j] = 1), open--;
      }
    }
    for (let j = 0; j < R; j++)
      for (const set of [rayHard[j]!, rayClear[j]!]) {
        for (let k = 0; k < set.len; k++) ends.push(set.at[k]!);
        off[2 * (i * R + j) + (set === rayHard[j] ? 1 : 2)] = ends.length;
      }
  }
  const baseIv = Float64Array.from(ends);
  /** The first point of label i's static hard (kind 0) or clear (kind 1) set on ray j; Infinity when empty. */
  const baseFirst = (i: number, j: number, kind: number) => {
    const q = 2 * (i * R + j) + kind;
    return off[q + 1]! > off[q]! ? baseIv[off[q]!]! : Infinity;
  };

  /** Label i's spot with its centre at t along d. */
  const at = (i: number, ray: number, d: Pt, t: number): Pos => {
    const { at: p, width, height } = labels[i]!;
    const box = rectAt(p.x + d.x * t - width / 2, p.y + d.y * t - height / 2, width, height);
    const q = nearestIn(box, p);
    const gap = Math.max(0, Math.hypot(q.x - p.x, q.y - p.y) - p.r);
    // From the marker's rim along the ray to where it enters the box.
    const e = Math.min(Math.abs(d.x) > EPS ? width / 2 / Math.abs(d.x) : Infinity, Math.abs(d.y) > EPS ? height / 2 / Math.abs(d.y) : Infinity);
    const leader: Segment | null =
      gap > Math.max(o.leaderAfter, m) ? [{ x: p.x + d.x * p.r, y: p.y + d.y * p.r }, { x: p.x + d.x * (t - e), y: p.y + d.y * (t - e) }] : null;
    return { ray, d, t, box, gap, leader, soft: 0, score: gap + TIE * t };
  };
  // Spots over soft obstacles are open only once every label that has a clear spot holds one.
  let mayCross = false;
  /** The nearest spot on ray j at the first point of a clear set, else of a hard set once spots over soft obstacles are open. */
  const first = (i: number, j: number, clear: number, hard: number): Pos | null =>
    clear < Infinity ? at(i, j, dirs[j]!, clear) : mayCross && hard < Infinity ? overSoft(i, at(i, j, dirs[j]!, hard)) : null;

  const order = (crowdedLast: boolean) =>
    labels.map((_l, i) => i).sort((a, b) => (crowdedLast ? density[a]! - density[b]! : density[b]! - density[a]!) || a - b);

  // The scene: where each label stands, and a bounding circle of its box and leader.
  const pos: (Pos | null)[] = labels.map(() => null);
  const ring: Disc[] = labels.map((l) => l.at);
  // Copies of the placed labels' rings, boxes (left, top, width, height) and leaders (a, b) for the ray loops.
  const ringX = new Float64Array(n);
  const ringY = new Float64Array(n);
  const ringR = new Float64Array(n);
  const box = new Float64Array(4 * n);
  const lead = new Float64Array(4 * n);
  const led = new Uint8Array(n);
  const put = (i: number, p: Pos) => {
    nearFor = -1;
    pos[i] = p;
    const c = (ring[i] = ringOf(p));
    [ringX[i], ringY[i], ringR[i]] = [c.x, c.y, c.r];
    [box[4 * i], box[4 * i + 1], box[4 * i + 2], box[4 * i + 3]] = [p.box.left, p.box.top, p.box.width, p.box.height];
    led[i] = p.leader ? 1 : 0;
    if (p.leader) [lead[4 * i], lead[4 * i + 1], lead[4 * i + 2], lead[4 * i + 3]] = [p.leader[0].x, p.leader[0].y, p.leader[1].x, p.leader[1].y];
  };
  /** Whether placed label k's ring can meet label i's box or leader anywhere along ray j. */
  const nearRayOf = (i: number, j: number, k: number) => {
    const ex = ringX[k]! - px[i]!;
    const ey = ringY[k]! - py[i]!;
    const along = ex * dx[j]! + ey * dy[j]!;
    const r = ringR[k]! + reach[i]! + m;
    return along > -r ? Math.abs(ex * dy[j]! - ey * dx[j]!) < r : ex * ex + ey * ey < r * r;
  };
  /**
   * Cuts what placed label k blocks on ray j of label i out of the free sets: the spots where the boxes meet, where
   * the box meets k's leader and, with `tails`, every spot past where i's leader would cross k's box or leader.
   */
  const cutPlaced = (i: number, j: number, k: number, hard: FreeSet | null, clear: FreeSet | null, tails: boolean) => {
    const x = px[i]!;
    const y = py[i]!;
    const ux = dx[j]!;
    const uy = dy[j]!;
    const w = hw[i]!;
    const h = hh[i]!;
    const l = box[4 * k]!;
    const t = box[4 * k + 1]!;
    const bw = box[4 * k + 2]!;
    const bh = box[4 * k + 3]!;
    if (!rayRect(x, y, ux, uy, l - w, t - h, l + bw + w, t + bh + h)) return cutLeader(i, j, k, hard, clear, tails);
    clear?.cut(T0, T1), hard?.cut(T0, T1);
    if (tails && rayRect(x, y, ux, uy, l - m, t - m, l + bw + m, t + bh + m) && T1 > pr[i]!) {
      const from = Math.max(T0, pr[i]!);
      hard?.cut(from, Infinity), clear?.cut(from, Infinity);
    }
    cutLeader(i, j, k, hard, clear, tails);
  };
  const cutLeader = (i: number, j: number, k: number, hard: FreeSet | null, clear: FreeSet | null, tails: boolean) => {
    if (!led[k]) return;
    const x = px[i]!;
    const y = py[i]!;
    const ux = dx[j]!;
    const uy = dy[j]!;
    const w = hw[i]!;
    const h = hh[i]!;
    const ax = lead[4 * k]!;
    const ay = lead[4 * k + 1]!;
    const bx = lead[4 * k + 2]!;
    const by = lead[4 * k + 3]!;
    if (raySegBox(x, y, ux, uy, ax, ay, bx, by, w, h)) clear?.cut(T0, T1), hard?.cut(T0, T1);
    if (tails) {
      const from = raySegHit(x, y, ux, uy, ax, ay, bx, by, pr[i]!);
      hard?.cut(from, Infinity), clear?.cut(from, Infinity);
    }
  };
  const take = (i: number) => {
    nearFor = -1;
    pos[i] = null;
  };
  const placedCount = () => pos.filter(Boolean).length;

  // The placed labels as seen from one label, gathered once per search of that label (the scene does not change
  // during one): nearest first, so that a ray with no room left is found out after a few cuts, each with the rays
  // its ring can reach (a first ray in [0, R) and a count past it).
  const byDist: number[] = [];
  const dist = new Float64Array(n);
  const kLo = new Int32Array(n);
  const kSpan = new Int32Array(n);
  let nearFor = -1;
  const gather = (i: number) => {
    if (nearFor === i) return;
    nearFor = i;
    byDist.length = 0;
    for (let k = 0; k < n; k++) {
      if (k === i || !pos[k]) continue;
      byDist.push(k);
      dist[k] = Math.hypot(ringX[k]! - px[i]!, ringY[k]! - py[i]!) - ringR[k]!;
      rayRange(i, ringX[k]!, ringY[k]!, ringR[k]!);
      kLo[k] = ((rayLo % R) + R) % R;
      kSpan[k] = Math.min(R - 1, rayHi - rayLo);
    }
    byDist.sort((a, b) => dist[a]! - dist[b]! || a - b);
  };
  /** Whether gathered label k's ring can reach ray j. */
  const onRay = (j: number, k: number) => (j - kLo[k]! + R) % R <= kSpan[k]!;

  /** Label i's nearest spot on ray j once the placed labels are cut out of its free sets, `w` favouring rays away from the crowd. */
  const spotOnRay = (i: number, j: number, w: number): Pos | null => {
    const q = 2 * (i * R + j);
    clearSet.load(baseIv, off[q + 1]!, off[q + 2]!);
    const hard = mayCross ? hardSet : null;
    hard?.load(baseIv, off[q]!, off[q + 1]!);
    const far = reach[i]! + m;
    for (const k of byDist) {
      if (dist[k]! > Math.max(clearSet.last(), hard ? hard.last() : -Infinity) + far) break;
      if (!onRay(j, k) || !nearRayOf(i, j, k)) continue;
      cutPlaced(i, j, k, hard, clearSet, true);
      if (!clearSet.len && !hard?.len) return null;
    }
    const d = dirs[j]!;
    const p = first(i, j, clearSet.first(), hard ? hard.first() : Infinity);
    if (p && w) p.score -= w * u * (d.x * out[i]!.x + d.y * out[i]!.y);
    return p;
  };
  // Each ray's static spot bounds what is left of it once placed labels are cut out; per label, rays best bound first.
  const bounds: { j: number; p: Pos }[][][] = [[], []];
  const boundsOf = (i: number, w: number) => {
    const make = () => {
      const all = dirs.flatMap((_d, j) => {
        const p = first(i, j, baseFirst(i, j, 1), baseFirst(i, j, 0));
        if (p && w) p.score -= w * u * (dirs[j]!.x * out[i]!.x + dirs[j]!.y * out[i]!.y);
        return p ? [{ j, p }] : [];
      });
      return all.sort((a, b) => better(a.p, b.p) || a.j - b.j);
    };
    return w ? make() : (bounds[+mayCross]![i] ??= make());
  };
  /** Label i's best free spot along its rays, `w` favouring rays away from the crowd. */
  const bestSpot = (i: number, w = 0): Pos | null => {
    let best: Pos | null = null;
    let gathered = false;
    for (const { j, p: bound } of boundsOf(i, w)) {
      if (best && better(bound, best) >= 0) break;
      if (!gathered) gather(i), (gathered = true);
      const p = spotOnRay(i, j, w);
      if (p && (!best || better(p, best) < 0)) best = p;
    }
    return best;
  };

  // The static obstacles in a uniform grid by their bounding circles (about one point per cell), for the exact checks.
  const cell = Math.max(u, Math.sqrt((frame.width * frame.height) / Math.max(1, n)));
  const gx = Math.max(1, Math.ceil(frame.width / cell));
  const gy = Math.max(1, Math.ceil(frame.height / cell));
  const col = (x: number) => Math.max(0, Math.min(gx - 1, Math.floor((x - frame.left) / cell)));
  const row = (y: number) => Math.max(0, Math.min(gy - 1, Math.floor((y - frame.top) / cell)));
  const grid: number[][] = Array.from({ length: gx * gy }, () => []);
  obs.forEach((b, k) => {
    for (let r = row(b.c.y - b.c.r); r <= row(b.c.y + b.c.r); r++) for (let q = col(b.c.x - b.c.r); q <= col(b.c.x + b.c.r); q++) grid[r * gx + q]!.push(k);
  });
  const seen = new Int32Array(obs.length);
  let stamp = 0;
  /** Calls fn for each obstacle whose bounding circle meets c, once each; stops when fn returns true. */
  const obsNear = (c: Disc, fn: (b: Obs) => boolean | void) => {
    stamp++;
    for (let r = row(c.y - c.r); r <= row(c.y + c.r); r++)
      for (let q = col(c.x - c.r); q <= col(c.x + c.r); q++)
        for (const k of grid[r * gx + q]!) {
          if (seen[k] === stamp) continue;
          seen[k] = stamp;
          if (!apart(obs[k]!.c, c) && fn(obs[k]!)) return;
        }
  };
  /** Whether t lies in label i's static hard (kind 0) or clear (kind 1) set on ray j. */
  const inBase = (i: number, j: number, kind: number, t: number) => {
    const q = 2 * (i * R + j) + kind;
    for (let e = off[q]!; e < off[q + 1]!; e += 2) if (t >= baseIv[e]! && t <= baseIv[e + 1]!) return true;
    return false;
  };
  /** -1 when label i's spot leaves the frame or meets a hard obstacle; else how many soft ones its box covers. */
  const staticSoft = (i: number, p: Pos): number => {
    // On a fixed ray the static sets answer first: they keep a clearance, so a spot inside the clear set meets
    // nothing and one inside the hard set meets no hard obstacle.
    if (p.ray >= 0 && inBase(i, p.ray, 1, p.t)) return 0;
    if (p.ray >= 0 && inBase(i, p.ray, 0, p.t)) return overSoft(i, p).soft;
    if (!contains(frame, p.box)) return -1;
    let soft = 0;
    obsNear(ringOf(p), (b) => {
      if (meetsBox(b.shape, p.box)) {
        if (b.hard) return (soft = -1) < 0;
        soft++;
      }
      if (p.leader && b.hard && !owns(i, b) && meetsSegment(b.shape, p.leader)) return (soft = -1) < 0;
    });
    return soft;
  };
  /** The spot with its count of soft obstacles. */
  const overSoft = (_i: number, p: Pos): Pos => {
    let soft = 0;
    const b = p.box;
    obsNear({ x: b.left + b.width / 2, y: b.top + b.height / 2, r: Math.hypot(b.width, b.height) / 2 }, (o) => void (!o.hard && meetsBox(o.shape, b) && soft++));
    p.soft = soft;
    return p;
  };
  /** Whether a spot clashes with placed label k: boxes overlap, a leader crosses the other box, or leaders cross. */
  const clash = (a: Pos, k: number) => {
    const l = box[4 * k]!;
    const t = box[4 * k + 1]!;
    const w = box[4 * k + 2]!;
    const h = box[4 * k + 3]!;
    const b = a.box;
    if (Math.min(b.left + b.width, l + w) - Math.max(b.left, l) > 0 && Math.min(b.top + b.height, t + h) - Math.max(b.top, t) > 0) return true;
    const la = a.leader;
    if (la && segBox(la[0].x, la[0].y, la[1].x, la[1].y, l, t, w, h)) return true;
    if (!led[k]) return false;
    const lb = pos[k]!.leader!;
    return segBox(lb[0].x, lb[0].y, lb[1].x, lb[1].y, b.left, b.top, b.width, b.height) || (!!la && segmentsCross(la, lb));
  };
  /** The placed labels a spot of label i clashes with; null if it is not valid on its own or clashes with more than max. */
  const conflicts = (i: number, p: Pos, max: number): number[] | null => {
    const soft = staticSoft(i, p);
    if (soft < 0) return null;
    if (soft && !mayCross) return null;
    p.soft = soft;
    const hit: number[] = [];
    const c = ringOf(p);
    // On a fixed ray, only gathered labels that reach the ray, and lie no farther than the box reaches, can clash.
    const gathered = nearFor === i && p.ray >= 0;
    const far = p.t + reach[i]! + m;
    for (let e = 0; e < (gathered ? byDist.length : n); e++) {
      const k = gathered ? byDist[e]! : e;
      if (gathered && dist[k]! > far) break;
      if (k === i || !pos[k] || (gathered && !onRay(p.ray, k))) continue;
      const ex = c.x - ringX[k]!;
      const ey = c.y - ringY[k]!;
      const r = c.r + ringR[k]!;
      if (ex * ex + ey * ey > r * r || !clash(p, k)) continue;
      if (hit.push(k) > max) return null;
    }
    return gathered ? hit.sort((a, b) => a - b) : hit;
  };

  type Eject = { p: Pos; blockers: number[]; cost: number[] };
  /**
   * Spots for label i that evict at most `max` placed labels, none locked by the current chain, cheapest first (fewest
   * evictions, then the least often evicted, then the shortest gap), one per set of evicted labels.
   */
  const ejections = (i: number, locked: (k: number) => boolean, history: number[], max: number, count: number): Eject[] => {
    // Along each ray: the first spot where the box alone is free, the ray's first static spot, and one a little beyond.
    const boxFree = (j: number) => {
      const q = 2 * (i * R + j);
      hardSet.load(baseIv, off[q]!, off[q + 1]!);
      for (const k of byDist) {
        if (dist[k]! > hardSet.last() + reach[i]! + m) break;
        if (onRay(j, k) && nearRayOf(i, j, k)) cutPlaced(i, j, k, hardSet, null, false);
      }
      return hardSet.first();
    };
    const found: Eject[] = [];
    // With one spot wanted, none evicting more labels than the best so far can win.
    let most = max;
    const tryAt = (j: number, t: number) => {
      const p = at(i, j, dirs[j]!, t);
      const hit = conflicts(i, p, most);
      if (!hit || hit.some(locked)) return;
      if (count === 1) most = hit.length;
      found.push({ p, blockers: hit, cost: [hit.length, hit.reduce((s, k) => s + history[k]!, 0), p.soft, p.gap] });
    };
    const distinct = TUNE.distinct * u;
    gather(i);
    for (let j = 0; j < R; j += Math.max(1, Math.round(R / o.ejectRays))) {
      const q = 2 * (i * R + j);
      if (off[q + 1] === off[q]) continue;
      const free = boxFree(j);
      if (free < Infinity) tryAt(j, free);
      const t0 = baseIv[off[q]!]!;
      if (Math.abs(t0 - free) > distinct) tryAt(j, t0);
      const t1 = t0 + TUNE.reach * u;
      if (t1 < baseIv[off[q]! + 1]! && Math.abs(t1 - free) > distinct) tryAt(j, t1);
    }
    const lex = (a: number[], b: number[]) => a.reduce((r, x, k) => r || x - b[k]!, 0);
    const seen = new Set<string>();
    return found
      .sort((a, b) => lex(a.cost, b.cost))
      .filter((e) => {
        const key = [...e.blockers].sort((a, b) => a - b).join();
        return !seen.has(key) && !!seen.add(key);
      })
      .slice(0, count);
  };

  /** Domino ejection: each label left out takes a spot by evicting labels, which re-place the same way down a chain. */
  const eject = (passes: number, branch: number) => {
    const history = labels.map(() => 1);
    const lock = labels.map(() => 0);
    let chain = 0;
    for (let pass = 0; pass < passes; pass++) {
      let improved = false;
      const left = order(true).filter((i) => !pos[i]);
      if (!left.length) return;
      for (const i of left) {
        if (pos[i]) continue;
        const free = bestSpot(i);
        if (free) {
          put(i, free);
          improved = true;
          continue;
        }
        for (const root of ejections(i, () => false, history, CHAIN.wide, branch)) {
          const id = ++chain;
          const undo: [number, Pos | null][] = [];
          const set = (k: number, p: Pos | null) => {
            undo.push([k, pos[k] ?? null]);
            if (p) put(k, p);
            else take(k);
            if (p) lock[k] = id;
          };
          const queue = [...root.blockers];
          for (const k of queue) set(k, null);
          set(i, root.p);
          let steps = 0;
          let ok = true;
          while (queue.length) {
            if (steps >= o.chainSteps || queue.length > o.queue) {
              ok = false;
              break;
            }
            const v = queue.shift()!;
            if (pos[v]) continue;
            const spot = bestSpot(v);
            if (spot) {
              set(v, spot);
              continue;
            }
            steps++;
            const max = !queue.length && steps <= CHAIN.wideSteps ? CHAIN.wide : 1;
            const next = ejections(v, (k) => lock[k] === id, history, max, 1)[0];
            if (!next) {
              ok = false;
              break;
            }
            for (const k of next.blockers) {
              set(k, null);
              queue.push(k);
              history[k]! += CHAIN.history;
            }
            set(v, next.p);
          }
          if (ok) {
            improved = true;
            break;
          }
          for (const [k, p] of undo.reverse()) if (p) put(k, p);
          else take(k);
        }
      }
      if (!improved) return;
    }
  };

  /** Whether p brings label i closer than q without covering more soft obstacles. */
  const closer = (p: Pos, q: Pos, by = m) => p.soft <= q.soft && p.gap < q.gap - by;

  const settle = TUNE.settle * u;
  /** Leader compaction: pull each label in to its best free spot, or swap it with the one label in its way. */
  const compact = () => {
    const history = labels.map(() => 1);
    for (let pass = 0; pass < o.compaction; pass++) {
      let improved = false;
      const far = labels.map((_l, i) => i).filter((i) => pos[i] && pos[i]!.gap > m).sort((a, b) => pos[b]!.gap - pos[a]!.gap || a - b);
      for (const i of far) {
        const old = pos[i]!;
        take(i);
        const p = bestSpot(i);
        if (p && closer(p, old)) improved = true;
        put(i, p && closer(p, old) ? p : old);
      }
      for (const i of far.slice(0, o.swaps)) {
        const old = pos[i]!;
        if (old.gap < settle) continue;
        take(i);
        let swapped = false;
        for (const c of ejections(i, () => false, history, 1, o.swapTries)) {
          if (c.blockers.length !== 1 || !closer(c.p, old, settle)) continue;
          const b = c.blockers[0]!;
          const oldB = pos[b]!;
          take(b);
          put(i, c.p);
          const nb = bestSpot(b);
          if (nb && nb.soft <= oldB.soft && c.p.gap + nb.gap < old.gap + oldB.gap - settle) {
            put(b, nb);
            swapped = improved = true;
            break;
          }
          take(i);
          put(b, oldB);
        }
        if (!swapped) put(i, old);
      }
      if (!improved) break;
    }
    // Polish: off the fixed rays, a little either side, the nearest valid distance by bisection.
    for (let i = 0; i < n; i++) {
      const old = pos[i];
      if (!old || old.gap < settle) continue;
      take(i);
      let best = old;
      const a0 = Math.atan2(old.d.y, old.d.x);
      for (let k = -o.turns; k <= o.turns; k++) {
        const a = a0 + (k * step) / (o.turns + 1);
        const d = { x: Math.cos(a), y: Math.sin(a) };
        const ok = (t: number) => {
          const p = at(i, -1, d, t);
          const hit = conflicts(i, p, 0);
          if (hit && !hit.length && (p.soft - best.soft || p.gap - best.gap) < 0) best = p;
          return !!hit && !hit.length;
        };
        let [lo, hi] = [Math.min(hw[i]!, hh[i]!) + labels[i]!.at.r, old.t];
        if (!ok(hi)) continue;
        for (let s = 0; s < o.halvings; s++) {
          const mid = (lo + hi) / 2;
          if (ok(mid)) hi = mid;
          else lo = mid;
        }
      }
      put(i, best);
    }
  };

  for (const i of order(false)) {
    const p = bestSpot(i, TUNE.outward);
    if (p) put(i, p);
  }
  if (placedCount() < n) eject(o.passes, o.branch);
  mayCross = true;
  if (placedCount() < n && obs.some((b) => !b.hard)) eject(o.passes, o.branch);
  compact();
  return pos.map((p, i) => p && { box: p.box, ...(p.leader ? { leader: p.leader } : {}), soft: staticSoft(i, p) > 0 });
}
