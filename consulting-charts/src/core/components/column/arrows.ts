// Difference and CAGR arrows over bars, shared by the column family and the waterfall. An arrow runs on the free side
// of its ends (below two negative ends, above otherwise), lifted clear of whatever stands on that side in its span.
import { type LabelSpec, type Mark, type Pt, type Reach, SPACE, em, measure } from "../../chart/index.ts";
import { cagrOf, cagrText, fmtSignedPct } from "../shared.ts";
import { isLine } from "../lines.ts";
import { type Pill, arrowMark, pillOf, pillSpec } from "./decor.ts";
import type { ColumnData } from "./data.ts";

/** A side of the value axis: 1 the positive side, -1 the negative. */
export type Dir = 1 | -1;

/** Something at column `ci` that reaches `ext` points past value `v` on side `dir`: a bar end and its label, a point. */
export type Top = { ci: number; v: number; ext: number; dir: Dir };

/** An arrow end: column ci, at u along the categories (in steps, ci at the column's centre); `at` is where its leg starts. */
export type End = { ci: number; u: number; value: number; at: number };

export type Arrow = Pill & {
  key: string;
  kind: "diff" | "cagr";
  from: End;
  to: End;
  dir: Dir;
  /** The arrow's room along the value axis, toward its ends and away from them. */
  inner: number;
  outer: number;
};

/** An arrow and its measured pill; `across` lays the pill across the value axis (bars). */
export function makeArrow(key: string, kind: Arrow["kind"], from: End, to: End, dir: Dir, text: string, fs: number, across = false, caption?: string): Arrow {
  const style = { size: fs };
  const m = measure(text, style);
  const cap = caption ? measure(caption, style) : undefined;
  const p = pillOf(m);
  const ch = cap?.height ?? 0;
  const half = Math.max(p.w, cap?.width ?? 0) / 2;
  // The caption stands above the pill: outward over the bars, inward under them.
  const [inner, outer] = across ? [half, half] : dir > 0 ? [p.h / 2, p.h / 2 + ch] : [p.h / 2 + ch, p.h / 2];
  return { key, kind, from, to, dir, text, m, ...p, caption: cap, inner, outer };
}

/** The column family's arrows resolved to their ends; `inner` is the gap share of a category step. */
export function columnArrows(D: ColumnData, fs: number, bar: boolean, inner: number): Arrow[] {
  if (D.is100) return [];
  const { state, cols, series } = D;
  const index = (label: string) => cols.findIndex((c) => c.label === label);
  const per = D.clustered ? Math.max(1, D.order.length) : 1;
  const endOf = (ci: number, name?: string) => {
    const named = series.findIndex((s) => s.name === name);
    const line = named >= 0 && isLine(series[named]) ? named : D.barIdx.length ? -1 : (D.lines[0] ?? -1);
    if (line >= 0) {
      const v = D.cats[ci]!.values[line];
      return v == null ? null : { ci, u: ci, value: v, lo: v, hi: v };
    }
    if (!D.clustered) return { ci, u: ci, value: cols[ci]!.total, lo: cols[ci]!.lo, hi: cols[ci]!.hi };
    const si = D.barIdx.includes(named) ? named : D.barIdx[0]!;
    const sg = cols[ci]!.segs.find((x) => x.si === si);
    return sg ? { ci, u: ci + (1 - inner) * ((sg.slot + 0.5) / per - 0.5), value: sg.value, lo: sg.lo, hi: sg.hi } : null;
  };
  type Raw = NonNullable<ReturnType<typeof endOf>>;
  const make = (kind: Arrow["kind"], n: number, spec: { from: string; to: string; series?: string; caption?: string }, text: (a: Raw, b: Raw) => string | null) => {
    const [i, j] = [index(spec.from), index(spec.to)];
    if (i < 0 || j < 0 || i === j) return [];
    const [a, b] = [endOf(i, spec.series), endOf(j, spec.series)];
    const t = a && b && text(a, b);
    if (!t) return [];
    const dir: Dir = a!.value < 0 && b!.value < 0 ? -1 : 1;
    const end = (e: Raw): End => ({ ci: e.ci, u: e.u, value: e.value, at: dir > 0 ? e.hi : e.lo });
    return [makeArrow(`${kind}${n}`, kind, end(a!), end(b!), dir, t, fs, bar, spec.caption)];
  };
  return [
    ...state.diffArrows.flatMap((spec, n) =>
      make("diff", n, spec, (a, b) => {
        const delta = b.value - a.value;
        if (spec.mode === "percent") return fmtSignedPct(a.value ? delta / Math.abs(a.value) : 0, 0);
        return (delta > 0 ? "+" : "") + D.fmt(delta);
      }),
    ),
    ...state.cagrArrows.flatMap((spec, n) =>
      make("cagr", n, spec, (a, b) => {
        const g = cagrOf(a.value, b.value, spec, Math.abs(b.ci - a.ci));
        return g && cagrText(g);
      }),
    ),
  ];
}

const span = (a: Arrow) => [Math.min(a.from.ci, a.to.ci), Math.max(a.from.ci, a.to.ci)] as const;
const overlap = (a: Arrow, z: Arrow) => a.dir === z.dir && span(a)[0] <= span(z)[1] && span(z)[0] <= span(a)[1];

/**
 * The reaches an arrow needs on its side, in the side's `dir * t` (as `fitSpan` takes them): clear of each top in its
 * span and of each earlier arrow it overlaps, so a sloped CAGR line passes over a level bracket. `half` is half a
 * bar's width in category steps: a sloped arrow clears a bar's corner, not just its centre.
 */
function reachesOf(n: number, arrows: Arrow[], tops: Top[], t: (v: number) => number, fs: number, half: number): Reach[] {
  const a = arrows[n]!;
  const d = a.dir;
  const T = (v: number) => d * t(v);
  const [lo, hi] = span(a);
  const [ta, tb] = [T(a.from.at), T(a.to.at)];
  const [ua, ub] = [a.from.u, a.to.u];
  // A CAGR arrow runs parallel to the chord through its ends: at u it stands this far (in T) under its higher end.
  const lift = (u: number) => {
    if (a.kind !== "cagr") return 0;
    const w = Math.min(Math.max(u, Math.min(ua, ub)), Math.max(ua, ub));
    return Math.max(ta, tb) - (ta + ((w - ua) / (ub - ua)) * (tb - ta));
  };
  const liftAt = (ci: number) => Math.max(lift(ci - half), lift(ci + half));
  const room = em(fs, SPACE.pad) + a.inner + a.outer;
  const own = tops.filter((e) => e.dir === d && e.ci >= lo && e.ci <= hi).map((e) => ({ a: T(e.v) + liftAt(e.ci), b: e.ext + room }));
  const under = arrows.slice(0, n).flatMap((z, m) => {
    if (!overlap(a, z)) return [];
    const cols = [Math.max(lo, span(z)[0]), Math.min(hi, span(z)[1])];
    return reachesOf(m, arrows, tops, t, fs, half).flatMap((r) => cols.map((ci) => ({ a: r.a + liftAt(ci), b: r.b + room })));
  });
  return [...own, ...under];
}

/** Every arrow's reaches, each on its side. */
export function arrowReaches(arrows: Arrow[], tops: Top[], t: (v: number) => number, fs: number, half: number): (Reach & { dir: Dir })[] {
  return arrows.flatMap((a, n) => reachesOf(n, arrows, tops, t, fs, half).map((r) => ({ ...r, dir: a.dir })));
}

/**
 * The arrows' marks and pill labels. A value stands `base + k * t(v)` points out from the axis edge; `at(e, o)` is
 * the page point at end e's position along the categories, `o` points out from the edge.
 */
export function arrowMarks(
  arrows: Arrow[], tops: Top[], t: (v: number) => number, k: number, base: number, at: (e: End, o: number) => Pt, fs: number, half: number,
): { marks: Mark[]; specs: LabelSpec[]; pills: Map<string, Pill> } {
  const pad = em(fs, SPACE.pad);
  const marks: Mark[] = [];
  const specs: LabelSpec[] = [];
  const pills = new Map<string, Pill>();
  const out = (v: number) => base + k * t(v);
  for (const [n, a] of arrows.entries()) {
    const d = a.dir;
    const T = (v: number) => d * t(v);
    const reach = Math.max(...reachesOf(n, arrows, tops, t, fs, half).map((r) => d * base + k * r.a + r.b));
    const level = d * (reach - a.outer);
    const ext = (e: End) => Math.max(0, ...tops.filter((x) => x.ci === e.ci && x.v === e.at && x.dir === d).map((x) => x.ext));
    let p: Pt, q: Pt;
    if (a.kind === "diff") {
      const leg = (e: End) => at(e, out(e.at) + d * (ext(e) + pad));
      const pts = [leg(a.from), at(a.from, level), at(a.to, level), leg(a.to)];
      pts.slice(1).forEach((z, m) => marks.push(arrowMark(pts[m]!, z, a.key, m === pts.length - 2)));
      [p, q] = [pts[1]!, pts[2]!];
    } else {
      const top = Math.max(T(a.from.at), T(a.to.at));
      [p, q] = [at(a.from, level - d * k * (top - T(a.from.at))), at(a.to, level - d * k * (top - T(a.to.at)))];
      marks.push(arrowMark(p, q, a.key));
    }
    pills.set(a.key, a);
    specs.push(pillSpec(a.key, a, p, q, fs));
  }
  return { marks, specs, pills };
}
