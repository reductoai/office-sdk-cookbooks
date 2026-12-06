// Decorations shared by the column family and the waterfall: the value-axis cut through bars, category breaks,
// arrows and their pills.
import {
  type Candidate, type LabelSpec, type Mark, type Measured, type Placed, type Pt, type Scale, COLORS, SPACE, STROKE,
  bottom, breakMarks, centre, clearance, cutLine, degrees, em, line, rectAt, sliding, textMark,
} from "../../chart/index.ts";

/** An arrow's label: its text in a white ellipse `w` by `h`, an optional caption above. */
export type Pill = { text: string; m: Measured; w: number; h: number; caption?: Measured };

/** The ellipse through the text box's corners. */
export const pillOf = (m: Measured) => ({ w: m.width * Math.SQRT2, h: m.height * Math.SQRT2 });

export const arrowMark = (a: Pt, b: Pt, key: string, head = true): Mark => ({
  kind: "line",
  role: "arrow",
  key,
  seg: [a, b],
  stroke: { color: COLORS.ink, weight: STROKE.trend, arrow: head },
});

/** A pill centred on the arrow from p to q, sliding along it either way when the middle is taken. */
export function pillSpec(id: string, a: Pill, p: Pt, q: Pt, fs: number): LabelSpec {
  const cap = a.caption?.height ?? 0;
  const mid = { x: (p.x + q.x) / 2, y: (p.y + q.y) / 2 };
  const at: Candidate = { box: rectAt(mid.x - a.w / 2, mid.y - a.h / 2 - cap, a.w, a.h + cap), text: a.m, align: "center", cost: 0, onOwn: true };
  const [dx, dy] = [(q.x - p.x) / 2, (q.y - p.y) / 2];
  const step = em(fs, SPACE.gap);
  return { id, text: a.text, key: id, role: "pill", color: COLORS.ink, candidates: [...sliding(at, dx, dy, step), ...sliding(at, -dx, -dy, step)] };
}

/**
 * The marks with placed pills added: a white ellipse with its text, its caption above. A pill's own arrow is cut
 * under its caption with text clearance, as the ellipse hides it under the text.
 */
export function withPills(marks: Mark[], placed: Placed[], pills: Map<string, Pill>): Mark[] {
  const caps = new Map(placed.flatMap(({ spec, at }) => {
    const c = pills.get(spec.id)?.caption;
    const k = c && clearance(c.size);
    return c && k ? [[spec.key, rectAt(centre(at.box).x - c.width / 2 - k.x, at.box.top - k.y, c.width + 2 * k.x, c.height + 2 * k.y)] as const] : [];
  }));
  const cut = marks.flatMap((m) => {
    const cap = m.kind === "line" && m.role === "arrow" ? caps.get(m.key ?? "") : undefined;
    return cap && m.kind === "line" ? cutLine(m, [cap]) : [m];
  });
  return [...cut, ...placed.flatMap(({ spec, at }): Mark[] => {
    const p = pills.get(spec.id)!;
    const box = rectAt(at.box.left, bottom(at.box) - p.h, at.box.width, p.h);
    const ink = { color: COLORS.ink, align: "center" as const };
    return [
      { kind: "rect", role: "pill", key: spec.key, rect: box, fill: COLORS.onDark, stroke: { color: COLORS.ink, weight: STROKE.axis }, preset: "Ellipse" },
      textMark(p.m, centre(box), 0.5, 0.5, ink, "pill-label", spec.key),
      ...(p.caption ? [textMark(p.caption, { x: centre(box).x, y: at.box.top }, 0.5, 0, ink, "pill-caption", spec.key)] : []),
    ];
  })];
}

/** A bar's extent: `u0..u1` across the categories, `lo..hi` in values. */
export type BarSpan = { u0: number; u1: number; lo: number; hi: number };

/**
 * The cut of a broken value axis: a white band rising across each bar that spans it, ruled on both edges and
 * reaching a pad past the bar. `across` maps (u, p) to the page (u along the categories, p along the values).
 */
export function cutMarks(s: Scale, bars: BarSpan[], fs: number, across: (u: number, p: number) => Pt): Mark[] {
  if (!s.cut) return [];
  const { from, to } = s.cut;
  const gap = em(fs, SPACE.breakGap);
  const pad = em(fs, SPACE.pad);
  const mid = s.mapT(s.t(from) + s.cut.gap / 2);
  const dir = Math.sign(s.r1 - s.r0);
  return bars.flatMap((b) => {
    if (!(b.lo <= from && b.hi >= to)) return [];
    const [u0, u1] = [b.u0 - pad, b.u1 + pad];
    const [a, z] = [across(u0, mid), across(u1, mid + (dir * gap) / 2)];
    const angle = Math.atan2(z.y - a.y, z.x - a.x);
    const length = Math.hypot(z.x - a.x, z.y - a.y);
    const thick = (gap / 2) * Math.abs(Math.cos(Math.atan2(gap / 2, u1 - u0)));
    const c = across((u0 + u1) / 2, mid);
    return [
      { kind: "rect", role: "cut", rect: rectAt(c.x - length / 2, c.y - thick / 2, length, thick), fill: COLORS.onDark, rotation: degrees(angle) },
      line(across(u0, mid), across(u1, mid + (dir * gap) / 2), "cut-edge"),
      line(across(u0, mid - (dir * gap) / 2), across(u1, mid), "cut-edge"),
    ];
  });
}

/** Category breaks: a `//` across the baseline at `p0` at each position `us`, on a white patch. */
export function categoryBreakMarks(us: number[], p0: number, fs: number, across: (u: number, p: number) => Pt, vertical: boolean): Mark[] {
  const gap = em(fs, SPACE.breakGap);
  return us.flatMap((u) => {
    const at = across(u, p0);
    // The patch spans the middle half of the gap, between the slashes.
    const half = gap / 2;
    const patch = vertical
      ? rectAt(at.x - STROKE.axis, at.y - half / 2, 2 * STROKE.axis, half)
      : rectAt(at.x - half / 2, at.y - STROKE.axis, half, 2 * STROKE.axis);
    return [{ kind: "rect", role: "break", rect: patch, fill: COLORS.onDark, obstacle: "none" } as Mark, ...breakMarks(at.x, at.y, gap, !vertical)];
  });
}
