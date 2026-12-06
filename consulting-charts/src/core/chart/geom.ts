// Plane geometry for layout and label placement. Points, y down.

export type Pt = { x: number; y: number };
/** A quarter turn in degrees, for mark rotations. */
export const QUARTER_TURN = 90;
export type Rect = { left: number; top: number; width: number; height: number };
export type Disc = Pt & { r: number };
export type Segment = [Pt, Pt];

export const radians = (deg: number) => (deg * Math.PI) / 180;

export const right = (r: Rect) => r.left + r.width;
/** Radians to degrees, for rotated marks. */
export const degrees = (rad: number) => (rad * 180) / Math.PI;
export const bottom = (r: Rect) => r.top + r.height;
export const centre = (r: Rect): Pt => ({ x: r.left + r.width / 2, y: r.top + r.height / 2 });
export const rectAt = (left: number, top: number, width: number, height: number): Rect => ({
  left,
  top,
  width,
  height,
});
export const inset = (r: Rect, d: number): Rect =>
  rectAt(r.left + d, r.top + d, Math.max(0, r.width - 2 * d), Math.max(0, r.height - 2 * d));

/** Whether two boxes share area more than `slack` deep on both axes. */
export const rectsMeet = (a: Rect, b: Rect, slack = 0) =>
  Math.min(right(a), right(b)) - Math.max(a.left, b.left) > slack &&
  Math.min(bottom(a), bottom(b)) - Math.max(a.top, b.top) > slack;

export const contains = (outer: Rect, r: Rect, slack = 1e-6) =>
  r.left >= outer.left - slack &&
  r.top >= outer.top - slack &&
  right(r) <= right(outer) + slack &&
  bottom(r) <= bottom(outer) + slack;

/** The point of a box nearest to `p`. */
export const nearestIn = (r: Rect, p: Pt): Pt => ({
  x: Math.max(r.left, Math.min(p.x, right(r))),
  y: Math.max(r.top, Math.min(p.y, bottom(r))),
});

export const discMeetsRect = (d: Disc, r: Rect, slack = 0) => {
  const q = nearestIn(r, d);
  return Math.hypot(q.x - d.x, q.y - d.y) < d.r - slack;
};

/** Whether a box lies inside a disc. */
export const rectInDisc = (r: Rect, d: Disc) =>
  [r.left, right(r)].every((x) =>
    [r.top, bottom(r)].every((y) => Math.hypot(x - d.x, y - d.y) <= d.r),
  );

/** Liang-Barsky clip of a segment to a box; null when it misses. */
export function clipSegment([a, b]: Segment, r: Rect): Segment | null {
  if (![a.x, a.y, b.x, b.y].every(Number.isFinite)) return null;
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  let t0 = 0;
  let t1 = 1;
  for (const [p, q] of [
    [-dx, a.x - r.left],
    [dx, right(r) - a.x],
    [-dy, a.y - r.top],
    [dy, bottom(r) - a.y],
  ] as const) {
    if (p === 0) {
      if (q < 0) return null;
      continue;
    }
    const t = q / p;
    if (p < 0) t0 = Math.max(t0, t);
    else t1 = Math.min(t1, t);
  }
  if (t1 - t0 < 1e-9) return null;
  const at = (t: number) => ({ x: a.x + dx * t, y: a.y + dy * t });
  return [at(t0), at(t1)];
}

export const segmentMeetsRect = (s: Segment, r: Rect) => clipSegment(s, r) !== null;

/** The pieces of a segment outside every rect, in order: a line broken where it would cross text. */
export function cutSegment(seg: Segment, rects: Rect[]): Segment[] {
  const [a, b] = seg;
  const len2 = (b.x - a.x) ** 2 + (b.y - a.y) ** 2 || 1;
  const t = (p: Pt) => ((p.x - a.x) * (b.x - a.x) + (p.y - a.y) * (b.y - a.y)) / len2;
  const at = (k: number): Pt => ({ x: a.x + (b.x - a.x) * k, y: a.y + (b.y - a.y) * k });
  const holes = rects
    .flatMap((r) => clipSegment(seg, r) ?? [])
    .reduce<number[][]>((out, p, i, all) => (i % 2 ? [...out, [t(all[i - 1]!), t(p)].sort((x, y) => x - y)] : out), [])
    .sort((x, y) => x[0]! - y[0]!);
  const out: Segment[] = [];
  let from = 0;
  for (const [h0, h1] of holes) {
    if (h0! > from + 1e-9) out.push([at(from), at(h0!)]);
    from = Math.max(from, h1!);
  }
  if (from < 1 - 1e-9) out.push([at(from), b]);
  return out;
}

const cross = (o: Pt, a: Pt, b: Pt) => (a.x - o.x) * (b.y - o.y) - (a.y - o.y) * (b.x - o.x);
/** Whether two segments cross (touching ends do not count). */
export const segmentsCross = ([a, b]: Segment, [c, d]: Segment) =>
  cross(a, b, c) * cross(a, b, d) < 0 && cross(c, d, a) * cross(c, d, b) < 0;

/** Whether a segment passes through a disc's interior. */
export function segmentMeetsDisc([a, b]: Segment, d: Disc, slack = 0): boolean {
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  const len2 = dx * dx + dy * dy;
  const t = len2 ? Math.max(0, Math.min(1, ((d.x - a.x) * dx + (d.y - a.y) * dy) / len2)) : 0;
  return Math.hypot(a.x + dx * t - d.x, a.y + dy * t - d.y) < d.r - slack;
}

/** A geometric obstacle: what label placement and the scene checks test against. */
/** `n` + 1 points along the cubic Bézier from `a` to `d` with control points `b` and `c`. */
export function cubic(a: Pt, b: Pt, c: Pt, d: Pt, n: number): Pt[] {
  return Array.from({ length: n + 1 }, (_, i) => {
    const t = i / n;
    const u = 1 - t;
    const [ka, kb, kc, kd] = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t];
    return { x: ka * a.x + kb * b.x + kc * c.x + kd * d.x, y: ka * a.y + kb * b.y + kc * c.y + kd * d.y };
  });
}

export type Shape =
  | { kind: "rect"; rect: Rect }
  | { kind: "disc"; disc: Disc }
  | { kind: "segment"; seg: Segment }
  /** A filled closed polygon (a ribbon). */
  | { kind: "polygon"; points: Pt[] };

const edgesOf = (pts: Pt[]): Segment[] => pts.map((p, i) => [p, pts[(i + 1) % pts.length]!]);

/** Even-odd point in polygon. */
function insidePolygon(p: Pt, pts: Pt[]): boolean {
  let inside = false;
  for (const [a, b] of edgesOf(pts))
    if (a.y > p.y !== b.y > p.y && p.x < a.x + ((p.y - a.y) * (b.x - a.x)) / (b.y - a.y)) inside = !inside;
  return inside;
}

const polygonMeetsRect = (pts: Pt[], r: Rect) =>
  edgesOf(pts).some((e) => segmentMeetsRect(e, r)) || insidePolygon(centre(r), pts);

export const shapeMeetsRect = (s: Shape, r: Rect, slack = 0): boolean =>
  s.kind === "rect"
    ? rectsMeet(s.rect, r, slack)
    : s.kind === "disc"
      ? discMeetsRect(s.disc, r, slack)
      : s.kind === "polygon"
        ? polygonMeetsRect(s.points, inset(r, slack))
        : segmentMeetsRect(s.seg, inset(r, slack));

export const shapeMeetsSegment = (s: Shape, seg: Segment): boolean =>
  s.kind === "rect"
    ? segmentMeetsRect(seg, s.rect)
    : s.kind === "disc"
      ? segmentMeetsDisc(seg, s.disc)
      : s.kind === "polygon"
        ? edgesOf(s.points).some((e) => segmentsCross(seg, e)) || insidePolygon(seg[0], s.points)
        : segmentsCross(seg, s.seg);
