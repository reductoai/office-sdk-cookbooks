// The one label placer, after Theophil and Schödl, "An Efficient Algorithm for Scatter Chart Labeling" (AAAI 2006):
// discrete candidates per label, the most constrained label placed first, each placement removing the candidates it
// blocks from the others, failed labels promoted to an earlier group and the whole run repeated, the best run kept.
import {
  type Disc,
  type Pt,
  type Rect,
  type Segment,
  bottom,
  centre,
  contains,
  nearestIn,
  rectAt,
  rectsMeet,
  right,
  segmentMeetsRect,
  segmentsCross,
  shapeMeetsRect,
  shapeMeetsSegment,
} from "./geom.ts";
import { EPS } from "./scale.ts";
import { type Blocker, type PointLabelOptions, placePoints } from "./point-labels.ts";
import { type Dropped, type Mark, type TextMark, cutLine, flatten, obstacleOf, shapesOf } from "./scene.ts";
import { type Measured, type TextStyle, clearance, em, textsMeet } from "./text.ts";
import { COLORS, LABEL_COST, MAX_LABEL_LINES, MIN_FONT, SHRINK, SPACE, STROKE } from "./theme.ts";

export type Align = NonNullable<TextStyle["align"]>;

/** One spot a label may take, in one shape. */
export type Candidate = {
  box: Rect;
  text: Measured;
  align: Align;
  /** Preference cost (rank, distance, shape); the placer adds the soft costs. */
  cost: number;
  /** A line from the anchor to the box, for a label set away from its anchor. */
  leader?: Segment;
  /** The label sits on its own marks (a name inside its bubble, a value inside its bar). */
  onOwn?: boolean;
  /** Text colour here, when it differs from the label's (white inside a dark bubble). */
  color?: string;
  /**
   * The key of one foreign hard mark this spot lies wholly on and may cover (a line's value inside a column the line
   * crosses, in the column's text colour); every other hard mark still blocks it.
   */
  on?: string;
  /** Degrees clockwise; `box` is then the turned text's bounds. */
  rotation?: number;
};

export type LabelSpec = {
  /** Unique and stable: ties are broken by it, so the result does not depend on input order. */
  id: string;
  text: string;
  /** Marks with this key are the label's own. */
  key?: string;
  role?: string;
  color: string;
  bold?: boolean;
  /** Higher goes in an earlier group, placed before lower ones. */
  priority?: number;
  candidates: Candidate[];
  /** A hand-placed label: drawn as is and an obstacle for the others. */
  fixed?: Candidate;
  /** Where the label would go with nothing in the way, reported if it is dropped (default: its first candidate). */
  home?: Rect;
  /**
   * A point's label: placed by the point solver (point-labels.ts) touching the marker `at` or out on a leader, after
   * the labels with candidates, which it keeps clear of, when none of its `candidates` (tried first) is clear.
   */
  point?: { at: Disc; text: Measured; within?: Rect };
};

/** `soft`: the label covers a soft mark (a line). */
export type Placed = { spec: LabelSpec; at: Candidate; soft?: boolean };
export type Placement = { placed: Placed[]; dropped: Dropped[] };

const obstaclesOf = (marks: Mark[]) =>
  flatten(marks).flatMap((m) => {
    const o = obstacleOf(m);
    // Text keeps its clearance from other text, so a text mark carries its size.
    const size = m.kind === "text" ? m.style.size : undefined;
    return o === "none" ? [] : shapesOf(m).map((shape) => ({ shape, hard: o === "hard", key: m.key, size }));
  });

/** The point solver casts rays: a filled polygon reaches it as its edges. */
const blockersOf = (marks: Mark[], text?: (r: Rect, size: number) => Rect): Blocker[] =>
  obstaclesOf(marks).flatMap(({ shape: s, size, ...o }) => {
    if (s.kind === "rect" && size !== undefined && text) return [{ shape: { kind: "rect", rect: text(s.rect, size) }, ...o }];
    if (s.kind !== "polygon") return [{ shape: s, ...o }];
    return s.points.map((p, i) => ({ shape: { kind: "segment" as const, seg: [p, s.points[(i + 1) % s.points.length]!] as Segment }, ...o }));
  });

/** A candidate with the number of soft marks it or its leader covers, and how many of those cross its text. */
type Score = { soft: number; onText: number; cost: number };
type Scored = Candidate & Score;
/**
 * Fewer soft crossings first, then fewer through the text, then lower cost: a label or its leader crosses a line only
 * when no clear spot is left, and a leader takes the crossing rather than the text.
 */
const better = (a: Score, b: Score) => a.soft - b.soft || a.onText - b.onText || a.cost - b.cost;

/** Whether two placed candidates may not both stand. */
function clash(a: Candidate, b: Candidate): boolean {
  if (textsMeet(a.box, a.text.size, b.box, b.text.size)) return true;
  if (a.leader && (segmentMeetsRect(a.leader, b.box) || (b.leader && segmentsCross(a.leader, b.leader)))) return true;
  return !!b.leader && segmentMeetsRect(b.leader, a.box);
}

/**
 * Places labels inside `bounds` so none overlaps another, none covers a hard mark that is not its own, and leaders
 * cross neither labels, hard foreign marks nor each other. A label or its leader covers soft marks (lines) only when
 * it has no clear spot.
 * Returns what it placed and what it dropped, with the reason.
 */
export function place(
  specs: LabelSpec[],
  marks: Mark[],
  bounds: Rect,
  fontSize: number,
  pointOptions: Partial<PointLabelOptions> = {},
): Placement {
  const first = placeCandidates(specs, marks, bounds);
  // A point label whose candidates found no clear spot goes to the solver.
  const kept = first.placed.filter((q) => !q.spec.point || !q.soft);
  // They keep the size their role took.
  const rest = specs
    .filter((s) => s.point && !s.fixed && !kept.some((q) => q.spec === s))
    .map((s) => {
      const size = first.sizes.get(s.role ?? "label");
      const text = s.candidates.map((c) => c.text).find((t) => t.size === size && t.lines.length === 1);
      return text ? { ...s, point: { ...s.point!, text } } : s;
    });
  return rest.length ? placeAround(rest, { ...first, placed: kept }, marks, bounds, fontSize, pointOptions) : first;
}

function placeCandidates(specs: LabelSpec[], marks: Mark[], bounds: Rect): Placement & { sizes: Map<string, number> } {
  const obstacles = obstaclesOf(marks);
  const fixed = specs.filter((s) => s.fixed);
  const free = specs.filter((s) => !s.fixed).sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
  const valid = new Map<LabelSpec, Scored[]>();
  for (const s of free) {
    const ok = s.candidates.flatMap((c) => {
      if (!contains(bounds, c.box)) return [];
      let soft = 0;
      let onText = 0;
      for (const o of obstacles) {
        const own = o.key !== undefined && o.key === s.key;
        if (c.leader && !own && shapeMeetsSegment(o.shape, c.leader)) {
          if (o.hard) return [];
          soft++;
        }
        const meets = o.size !== undefined && o.shape.kind === "rect" ? textsMeet(o.shape.rect, o.size, c.box, c.text.size) : shapeMeetsRect(o.shape, c.box, EPS);
        if (!meets) continue;
        if (o.hard && !(own && c.onOwn) && !(c.on !== undefined && o.key === c.on)) return [];
        if (!o.hard) soft++, onText++;
      }
      return [{ ...c, soft, onText }];
    });
    valid.set(s, ok.sort(better));
  }

  // Labels of one role share one size: a role steps down the ladder as a whole while that places more of it.
  const roleOf = (s: LabelSpec) => s.role ?? "label";
  const roles = [...new Set(free.map(roleOf))];
  const sizesOf = (r: string) => free.filter((s) => roleOf(s) === r).flatMap((s) => s.candidates.map((c) => c.text.size));
  const ladder = new Map(roles.map((r) => [r, [...new Set(sizesOf(r))].sort((x, y) => y - x)]));
  const step = new Map(roles.map((r) => [r, 0]));
  const atStep = (s: LabelSpec) => {
    const [want, below = 0] = ladder.get(roleOf(s))!.slice(step.get(roleOf(s))!);
    return valid.get(s)!.filter((c) => c.text.size <= want! + 1e-9 && c.text.size > below + 1e-9);
  };
  const solveAt = () => solve(free, fixed, new Map(free.map((s) => [s, atStep(s)])));
  let best = solveAt();
  // Each round takes the move that drops fewest: one role, or all that drop labels, some steps down (fewer steps on a
  // tie). It ends when no move drops fewer.
  for (;;) {
    const short = roles.filter((r) => step.get(r)! + 1 < ladder.get(r)!.length && best.failed.some((s) => roleOf(s) === r && valid.get(s)!.length));
    if (!short.length) break;
    const groups = short.length > 1 ? [...short.map((r) => [r]), short] : [short];
    let top: { moves: [string, number][]; p: typeof best } | undefined;
    for (let d = 1; d < Math.max(...short.map((r) => ladder.get(r)!.length)); d++)
      for (const rs of groups) {
        const moves = rs.filter((r) => step.get(r)! + d < ladder.get(r)!.length).map((r): [string, number] => [r, step.get(r)! + d]);
        if (!moves.length) continue;
        const was = new Map(step);
        for (const [r, k] of moves) step.set(r, k);
        const p = solveAt();
        for (const [r, k] of was) step.set(r, k);
        if (p.failed.length < (top?.p ?? best).failed.length) top = { moves, p };
      }
    if (!top) break;
    for (const [r, k] of top.moves) step.set(r, k);
    best = top.p;
  }
  const { at, failed } = best;
  return {
    sizes: new Map(roles.map((r) => [r, ladder.get(r)![step.get(r)!]!])),
    placed: [...fixed.map((spec) => ({ spec, at: spec.fixed! })), ...free.flatMap((spec) => (at.has(spec) ? [{ spec, at: at.get(spec)!, soft: (at.get(spec) as Scored).soft > 0 }] : []))],
    dropped: failed.filter((s) => !s.point).map((s) => ({
      text: s.text,
      box: s.home ?? s.candidates[0]?.box ?? rectAt(bounds.left, bounds.top, 0, 0),
      reason: valid.get(s)!.length ? "crowded out by other labels" : "no spot clear of marks and frame",
    })),
  };
}

/** Places the free labels, each on one of its `valid` candidates, around the fixed ones. */
function solve(free: LabelSpec[], fixed: LabelSpec[], valid: Map<LabelSpec, Scored[]>) {
  const group = new Map(free.map((s) => [s, -(s.priority ?? 0)]));
  const run = () => {
    const live = new Map(
      [...valid].map(([s, cs]) => [s, cs.filter((c) => !fixed.some((f) => clash(f.fixed!, c)))]),
    );
    const placed: Placed[] = [];
    const failed: LabelSpec[] = [];
    while (live.size) {
      let pick: LabelSpec | null = null;
      for (const s of live.keys()) {
        if (!pick) pick = s;
        const [gs, gp] = [group.get(s)!, group.get(pick)!];
        if (gs < gp || (gs === gp && live.get(s)!.length < live.get(pick)!.length)) pick = s;
      }
      const cs = live.get(pick!)!;
      live.delete(pick!);
      if (!cs.length) {
        failed.push(pick!);
        continue;
      }
      const at = cs[0]!;
      placed.push({ spec: pick!, at });
      for (const [s, others] of live) live.set(s, others.filter((c) => !clash(at, c)));
    }
    const total = (k: "soft" | "onText" | "cost") => placed.reduce((sum, p) => sum + (p.at as Scored)[k], 0);
    return { placed, failed, soft: total("soft"), onText: total("onText"), cost: total("cost") };
  };

  let best = run();
  // Each round promotes every failed label one group earlier; a label is promoted at most once.
  const promoted = new Set<LabelSpec>();
  for (let last = best; last.failed.some((s) => !promoted.has(s) && valid.get(s)!.length); ) {
    for (const s of last.failed) {
      if (promoted.has(s)) continue;
      promoted.add(s);
      group.set(s, group.get(s)! - 1);
    }
    last = run();
    if (last.failed.length < best.failed.length || (last.failed.length === best.failed.length && better(last, best) < 0))
      best = last;
  }
  // Repair: move each label to its cheapest spot free of the others, and place failed labels that now fit, until
  // nothing changes. Every move lowers the total cost or places a label, so it ends.
  const at = new Map(best.placed.map((p) => [p.spec, p.at]));
  const freeSpot = (s: LabelSpec) =>
    valid.get(s)!.find(
      (c) => !fixed.some((f) => clash(f.fixed!, c)) && ![...at].some(([o, oc]) => o !== s && clash(oc, c)),
    );
  for (let changed = true; changed; ) {
    changed = false;
    for (const s of free) {
      const c = freeSpot(s);
      const now = at.get(s);
      if (c && (!now || better(c, now as Scored) < -1e-9)) {
        at.set(s, c);
        changed = true;
      }
    }
  }
  return { at, failed: free.filter((s) => !at.has(s)) };
}

/**
 * No ejection: for the tries that only pick a font size and wraps. A greedy solve is about a tenth of a full one on a
 * crowded scatter, and the ladder may run a dozen tries.
 */
const SCOUT: Partial<PointLabelOptions> = { passes: 0, compaction: 0, swaps: 0 };

/**
 * Places the labels `build` makes at a font size, each in its number of lines: the labels dropped or over a soft mark
 * wrap to `MAX_LABEL_LINES` once; while any still is, all shrink together down `SHRINK`, not under `MIN_FONT`. The tries
 * run the point solver without ejection; the one that drops fewest, then covers fewest soft marks, is placed again
 * in full unless it was already clean.
 */
export function placeFitting(
  build: (size: number, lines: (id: string) => number) => LabelSpec[],
  marks: Mark[],
  bounds: Rect,
  fontSize: number,
): Placement {
  const wrapped = new Set<string>();
  const score = (p: Placement) => [p.dropped.length, p.placed.filter((q) => q.soft).length] as const;
  const worse = (p: Placement, q: Placement) => (score(p)[0] - score(q)[0] || score(p)[1] - score(q)[1]) > 0;
  let best: { p: Placement; size: number; wrapped: Set<string> } | undefined;
  for (const k of SHRINK.filter((k, n) => !n || fontSize * k >= MIN_FONT)) {
    for (let round = 0, more = true; more && round < 2; round++) {
      const lines = (id: string) => (wrapped.has(id) ? MAX_LABEL_LINES : 1);
      const specs = build(fontSize * k, lines);
      const p = place(specs, marks, bounds, fontSize * k, SCOUT);
      if (!best || worse(best.p, p)) best = { p, size: fontSize * k, wrapped: new Set(wrapped) };
      const clear = new Set(p.placed.filter((q) => !q.soft).map((q) => q.spec.id));
      more = false;
      for (const s of specs) if (!clear.has(s.id) && !wrapped.has(s.id)) more = !!wrapped.add(s.id);
    }
    if (!score(best!.p).some(Boolean)) return best!.p;
  }
  const { size, wrapped: w } = best!;
  const full = place(build(size, (id) => (w.has(id) ? MAX_LABEL_LINES : 1)), marks, bounds, size);
  return worse(full, best!.p) ? best!.p : full;
}

/** The part of `a` inside `b` (empty when they do not meet). */
function cut(a: Rect, b: Rect): Rect {
  const [l, t] = [Math.max(a.left, b.left), Math.max(a.top, b.top)];
  return rectAt(l, t, Math.max(0, Math.min(right(a), right(b)) - l), Math.max(0, Math.min(bottom(a), bottom(b)) - t));
}

/** Point labels through the solver, clear of the marks and of the labels placed before them. */
function placeAround(
  specs: LabelSpec[],
  before: Placement,
  marks: Mark[],
  bounds: Rect,
  fontSize: number,
  options: Partial<PointLabelOptions>,
): Placement {
  // The solver keeps the clearance of its own size; text of another size gets the difference, so the gap is the mean.
  const own = clearance(fontSize);
  const asText = (r: Rect, size: number): Rect => {
    const c = clearance((size + fontSize) / 2);
    const [dx, dy] = [c.x - own.x, c.y - own.y];
    return rectAt(r.left - dx, r.top - dy, r.width + 2 * dx, r.height + 2 * dy);
  };
  const obstacles = [
    ...blockersOf(marks, asText),
    ...before.placed.flatMap(({ at }): Blocker[] => [
      { shape: { kind: "rect", rect: asText(at.box, at.text.size) }, hard: true },
      ...(at.leader ? [{ shape: { kind: "segment", seg: at.leader }, hard: true } as const] : []),
    ]),
  ];
  const labels = specs.map((s) => ({ at: s.point!.at, width: s.point!.text.width, height: s.point!.text.height, key: s.key }));
  // The solver has one frame: the bounds, cut to every label's own area (a line's labels keep off the category axis).
  const frame = specs.reduce((f, s) => (s.point!.within ? cut(f, s.point!.within) : f), bounds);
  const out = placePoints(labels, obstacles, frame, { pad: clearance(fontSize), leaderAfter: em(fontSize, SPACE.near), ...options });
  return {
    placed: [
      ...before.placed,
      ...specs.flatMap((spec, i): Placed[] => {
        const p = out[i];
        return p ? [{ spec, soft: p.soft, at: { box: p.box, text: spec.point!.text, align: "center", cost: 0, ...(p.leader ? { leader: p.leader } : {}) } }] : [];
      }),
    ],
    dropped: [
      ...before.dropped,
      ...specs.flatMap((s, i) =>
        out[i] ? [] : [{ text: s.text, box: s.home ?? rectAt(s.point!.at.x, s.point!.at.y, s.point!.text.width, s.point!.text.height), reason: "crowded out by other labels" }],
      ),
    ],
  };
}

/** The marks with every breaking line cut where placed labels cross it, a clearance either side. */
export function breakUnder(marks: Mark[], p: Placement): Mark[] {
  const boxes = p.placed.map(({ at }) => {
    const c = clearance(at.text.size);
    return rectAt(at.box.left - c.x, at.box.top - c.y, at.box.width + 2 * c.x, at.box.height + 2 * c.y);
  });
  return marks.flatMap((m) => (m.kind === "line" && m.breaks ? cutLine(m, boxes) : [m]));
}

/** The scene marks of placed labels: their text and leaders. */
export function labelMarks(p: Placement): Mark[] {
  return p.placed.flatMap(({ spec, at }): Mark[] => {
    const b = at.box;
    const turned = !!at.rotation && at.rotation % 180 !== 0;
    const text: TextMark = {
      kind: "text",
      role: spec.role ?? "label",
      key: spec.key,
      box: turned ? { left: b.left + (b.width - b.height) / 2, top: b.top + (b.height - b.width) / 2, width: b.height, height: b.width } : b,
      ...(at.rotation ? { rotation: at.rotation } : {}),
      ...(at.on !== undefined ? { on: at.on } : {}),
      lines: at.text.lines,
      style: { size: at.text.size, color: at.color ?? spec.color, bold: spec.bold, align: at.align },
    };
    if (!at.leader) return [text];
    return [{ kind: "line", role: "leader", name: "cc-leader", key: spec.key, seg: at.leader, stroke: { color: COLORS.ink, weight: STROKE.leader } }, text];
  });
}

/** Directions in preference order: below, above, right, left, then the corners. */
export const PREFERRED: Pt[] = [
  { x: 0, y: 1 },
  { x: 0, y: -1 },
  { x: 1, y: 0 },
  { x: -1, y: 0 },
  { x: Math.SQRT1_2, y: -Math.SQRT1_2 },
  { x: -Math.SQRT1_2, y: -Math.SQRT1_2 },
  { x: Math.SQRT1_2, y: Math.SQRT1_2 },
  { x: -Math.SQRT1_2, y: Math.SQRT1_2 },
];

/** Directions between the preferred ones, tried after them at each distance. */
const BETWEEN: Pt[] = PREFERRED.map((_d, i) => {
  const a = Math.PI / 8 + (i * Math.PI) / 4;
  return { x: Math.cos(a), y: Math.sin(a) };
});

const alignFor = (d: Pt): Align => (Math.abs(d.x) < 1e-6 ? "center" : d.x > 0 ? "left" : "right");

/** The box of size w x h whose edge point facing back along `d` sits at `p`. */
function boxFrom(p: Pt, d: Pt, w: number, h: number): Rect {
  const m = Math.max(Math.abs(d.x), Math.abs(d.y));
  return rectAt(p.x + (d.x / m - 1) * (w / 2), p.y + (d.y / m - 1) * (h / 2), w, h);
}

/** The leader from a disc's rim to the nearest point of a box. */
function leaderTo(d: Disc, box: Rect): Segment | undefined {
  const to = nearestIn(box, d);
  const len = Math.hypot(to.x - d.x, to.y - d.y);
  if (len <= d.r) return undefined;
  return [{ x: d.x + ((to.x - d.x) * d.r) / len, y: d.y + ((to.y - d.y) * d.r) / len }, to];
}

/** The box w x h out from a disc along unit direction `d`, as near as it goes with its nearest point `gap` off the rim. */
export function touching(disc: Disc, d: Pt, w: number, h: number, gap: number): Rect {
  const o = boxFrom({ x: 0, y: 0 }, d, w, h);
  const reach = disc.r + gap;
  // The box's gap to the centre on each axis grows as a + u t; it is clear when their length reaches `reach`.
  const [ax, ay] = [d.x >= 0 ? o.left : -right(o), d.y >= 0 ? o.top : -bottom(o)];
  const [ux, uy] = [Math.abs(d.x), Math.abs(d.y)];
  let t = Math.min(ux > EPS ? (reach - ax) / ux : Infinity, uy > EPS ? (reach - ay) / uy : Infinity);
  // Nearest at a corner: |(ax + ux t, ay + uy t)| = reach, with u a unit vector.
  const b = ax * ux + ay * uy;
  const q = b * b - (ax * ax + ay * ay - reach * reach);
  if (q >= 0) {
    const tq = -b + Math.sqrt(q);
    if (tq < t && ax + ux * tq > 0 && ay + uy * tq > 0) t = tq;
  }
  t = Math.max(0, t);
  return rectAt(disc.x + o.left + d.x * t, disc.y + o.top + d.y * t, w, h);
}

/**
 * Candidates around a disc (a point when r is 0), for each shape: the box touches the disc a pad away in each
 * direction, then steps outward until it leaves `bounds` or its leader would be longer than `reach`. Past `SPACE.near`
 * a label hangs on a leader.
 * `dirs` defaults to that order; a pie passes its slice's angle. `from` is the point the label belongs to
 * when it is not the disc's centre (a slice's rim point): nearness, cost and the leader are measured from it.
 */
export function around(
  anchor: Disc,
  shapes: (Measured & { rank: number })[],
  bounds: Rect,
  fontSize: number,
  dirs: Pt[] = PREFERRED,
  from?: Pt,
  reach = Infinity,
): Candidate[] {
  const out: Candidate[] = [];
  const extra = dirs === PREFERRED ? BETWEEN : [];
  const pad = em(fontSize, SPACE.pad);
  const step = em(fontSize, SPACE.gap);
  const near = em(fontSize, SPACE.near);
  for (const shape of shapes) {
    for (let gap = pad; gap <= reach + pad; gap += step) {
      let any = false;
      [...dirs, ...extra].forEach((d, rank) => {
        const box = touching(anchor, d, shape.width, shape.height, gap);
        if (!rectsMeet(box, bounds)) return;
        any = true;
        const to = from && nearestIn(box, from);
        const dist = from ? Math.hypot(to!.x - from.x, to!.y - from.y) : gap;
        const leader = dist <= near ? undefined : from ? ([from, to!] as Segment) : leaderTo(anchor, box);
        if (leader && Math.hypot(leader[1].x - leader[0].x, leader[1].y - leader[0].y) > reach) return;
        out.push({
          box,
          text: shape,
          align: alignFor(d),
          leader,
          cost:
            dist +
            em(fontSize, LABEL_COST.rank * Math.min(rank, dirs.length) + LABEL_COST.shape * shape.rank) +
            (leader ? em(fontSize, LABEL_COST.leader) : 0),
        });
      });
      if (!any) break;
    }
  }
  return out;
}

/** The candidate centred on a point, for a label that sits on its own mark. */
export const centred = (c: Pt, text: Measured, cost = 0): Candidate => ({
  box: rectAt(c.x - text.width / 2, c.y - text.height / 2, text.width, text.height),
  text,
  align: "center",
  cost,
  onOwn: true,
});

/**
 * Candidates for a rect's label (a bar segment's value): centred inside at each shape that fits, drawn in `inside`
 * colour, then beside the rect on `sides` in order of preference.
 */
export function inOrBeside(
  r: Rect,
  shapes: (Measured & { rank: number })[],
  fontSize: number,
  sides: ("above" | "below" | "left" | "right")[] = [],
  inside?: string,
): Candidate[] {
  // A rect thinner than a hairline reads as a line, not a mark: a label beside it would label nothing visible.
  if (Math.min(r.width, r.height) < STROKE.axis) return [];
  const pad = em(fontSize, SPACE.pad);
  const cost = (m: { rank: number }, rank: number) => em(fontSize, LABEL_COST.rank * rank + LABEL_COST.shape * m.rank);
  // Inside, centred is best; a box may also slide toward any of the rect's ends (off a line across it).
  const within = shapes
    .filter((m) => m.width + 2 * pad <= r.width && m.height <= r.height)
    .flatMap((m) => {
      const c = { ...centred(centre(r), m, cost(m, 0)), color: inside };
      const [sx, sy] = [(r.width - 2 * pad - m.width) / 2, (r.height - 2 * pad - m.height) / 2];
      const ends = ([[sx, 0], [0, sy]] as const).filter(([dx, dy]) => dx + dy > 0);
      return [c, ...ends.flatMap(([dx, dy]) => [...sliding(c, -dx, -dy, pad).slice(1), ...sliding(c, dx, dy, pad).slice(1)])];
    });
  return [...within, ...besides(r, shapes, fontSize, sides, 1)];
}

/**
 * Candidates beside a rect on `sides` in order of preference. Beside a short rect a centred box overhangs both its
 * ends: it may also be flush with either end, still level with the rect (a box wholly past an end reads as the next
 * mark's label).
 */
export function besides(r: Rect, shapes: (Measured & { rank: number })[], fontSize: number, sides: ("above" | "below" | "left" | "right")[], rank0 = 0): Candidate[] {
  return shapes.flatMap((m) =>
    sides.flatMap((side, i) => {
      const c = beside(r, m, side, fontSize, em(fontSize, LABEL_COST.rank * (i + rank0) + LABEL_COST.shape * m.rank));
      const flat = side === "above" || side === "below";
      const slack = flat ? (m.width - r.width) / 2 : (m.height - r.height) / 2;
      if (slack <= 0) return [c];
      return [c, ...[-1, 1].map((d) => (flat ? sliding(c, d * slack, 0, slack) : sliding(c, 0, d * slack, slack))[1]!)];
    }),
  );
}

/** Candidates that slide a box from `from` toward `to` in steps of `step`, each step costing its length. */
export function sliding(from: Candidate, dx: number, dy: number, step: number): Candidate[] {
  const len = Math.hypot(dx, dy);
  const n = step > 0 ? Math.floor(len / step) : 0;
  return Array.from({ length: n + 1 }, (_x, i) => ({
    ...from,
    box: { ...from.box, left: from.box.left + (dx * i) / Math.max(1, n), top: from.box.top + (dy * i) / Math.max(1, n) },
    cost: from.cost + (len * i) / Math.max(1, n),
  }));
}

/** A box's spot beside a rect: above, below, left or right of it, a pad away (labels over bars). */
export function beside(r: Rect, text: Measured, side: "above" | "below" | "left" | "right", fontSize: number, cost = 0): Candidate {
  const pad = em(fontSize, SPACE.pad);
  const cx = r.left + r.width / 2 - text.width / 2;
  const cy = r.top + r.height / 2 - text.height / 2;
  const [left, top, align]: [number, number, Align] =
    side === "above"
      ? [cx, r.top - pad - text.height, "center"]
      : side === "below"
        ? [cx, bottom(r) + pad, "center"]
        : side === "left"
          ? [r.left - pad - text.width, cy, "right"]
          : [right(r) + pad, cy, "left"];
  return { box: rectAt(left, top, text.width, text.height), text, align, cost };
}

/**
 * The 1-D spreader: moves items (centre `y`, extent `h`) apart so none overlaps, in order, each as near its wish as
 * the others allow (least squares, by pooling adjacent violators), within [lo, hi] when they fit. Items keep `gap`
 * apart, narrowed towards `least` when that is what fits them in [lo, hi].
 */
export function spread(items: { y: number; h: number }[], gap: number, lo = -Infinity, hi = Infinity, least = gap): void {
  items.sort((p, q) => p.y - q.y);
  const free = hi - lo - items.reduce((s, it) => s + it.h, 0);
  if (items.length > 1 && Number.isFinite(free)) gap = Math.max(least, Math.min(gap, free / (items.length - 1)));
  const off: number[] = [];
  items.forEach((it, i) => off.push(i ? off[i - 1]! + items[i - 1]!.h / 2 + gap + it.h / 2 : 0));
  const blocks: { sum: number; n: number }[] = [];
  for (const [i, it] of items.entries()) {
    blocks.push({ sum: it.y - off[i]!, n: 1 });
    while (blocks.length > 1) {
      const b = blocks[blocks.length - 1]!;
      const a = blocks[blocks.length - 2]!;
      if (a.sum / a.n <= b.sum / b.n) break;
      blocks.splice(-2, 2, { sum: a.sum + b.sum, n: a.n + b.n });
    }
  }
  if (!items.length) return;
  const first = lo + items[0]!.h / 2;
  const last = hi - items.at(-1)!.h / 2 - off.at(-1)!;
  let i = 0;
  for (const b of blocks)
    for (let k = 0; k < b.n; k++, i++) {
      const base = Math.max(first, Math.min(b.sum / b.n, Math.max(first, last)));
      items[i]!.y = base + off[i]!;
    }
}
