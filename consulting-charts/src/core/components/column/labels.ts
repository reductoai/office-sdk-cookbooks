// A column chart's label specs: segment values, totals, series names and rates, the value line and the 100% marker.
import {
  type Candidate, type Guide, QUARTER_TURN, type LabelSpec, type Mark, type Measured, type Pt, type Rect, COLORS, LABEL_COST, MAX_LABEL_LINES, SPACE, STROKE,
  around, beside, bottom, clearance, em, fit, inOrBeside, labelShapes, line, measure, rectAt, right, sizesFor, spread,
} from "../../chart/index.ts";
import type { StackedColumnState } from "../column-state.ts";
import { findOverride, withOverride } from "../labels.ts";
import { rate } from "../lines.ts";
import { fmtSignedPct } from "../shared.ts";
import { isDark } from "../../chart/theme.ts";
import type { Col, ColumnData, Seg } from "./data.ts";
import { type Laid, segKey } from "./frame.ts";

/** The texts of segment labels and totals, overrides applied. */
export function labelTexts(D: ColumnData) {
  const labels = D.state.labels;
  const segOverride = (s: Seg) => findOverride(labels, D.series[s.si]?.name, D.cols[s.ci]!.label);
  return {
    segOverride,
    segText: (s: Seg) => {
      const o = segOverride(s);
      return o?.hidden ? "" : (o?.text ?? D.segText(s, o));
    },
    totalText: (c: Col) => {
      const o = findOverride(labels, "total", c.label);
      // A lone segment's total would repeat its label.
      const repeats = !D.is100 && c.segs.length === 1 && !o?.text;
      return D.showTotals && !o?.hidden && !repeats ? (o?.text ?? D.fmtTotal(c.total)) : null;
    },
  };
}

const oneLine = (text: string, size: number) => labelShapes(text, { size }).filter((m) => m.lines.length === 1);

/** Segment values: inside a stack segment or beside it; a cluster's past its bar's end at one shared size. */
export function segmentSpecs(L: Laid, clusterFs: number): LabelSpec[] {
  const { D, O, fs, b } = L;
  const { segText, segOverride } = labelTexts(D);
  // A segment's label stays in its own category's band, so it cannot read as a neighbour's.
  // Stack labels share one size: the largest at which each label that can fit across its bar does.
  const across = (size: number) => (sg: Seg) => {
    const r = L.segBox(sg);
    return labelShapes(segText(sg), { size }).some((m) => m.size === size && (O.bar ? m.height <= r.height : m.width + 2 * em(size, SPACE.pad) <= r.width));
  };
  const fitting = D.clustered ? [] : D.cols.flatMap((c) => c.segs.filter((sg) => segText(sg))).filter(across(sizesFor(fs).at(-1)!));
  const stackFs = sizesFor(fs).find((size) => fitting.every(across(size))) ?? fs;
  const inBand = (ci: number) => (c: Candidate) => {
    const [lo, hi] = O.bar ? [c.box.top, bottom(c.box)] : [c.box.left, right(c.box)];
    return Math.abs(lo + hi - 2 * b.centre(ci)) / 2 + (hi - lo) / 2 <= b.step / 2;
  };
  return D.cols.flatMap((c) =>
    c.segs.flatMap((sg) => {
      const text = segText(sg);
      if (!text) return [];
      const r = L.segBox(sg);
      const fill = D.series[sg.si]!.color;
      const id = segKey(sg);
      const candidates = D.clustered
        ? oneLine(text, fs).filter((m) => m.size <= clusterFs).map((m, k) => beside(r, m, O.out(sg.value), fs, em(fs, LABEL_COST.shape * k)))
        : inOrBeside(r, labelShapes(text, { size: stackFs }).filter((m) => m.size === stackFs), stackFs, O.across, isDark(fill) ? COLORS.onDark : COLORS.ink).filter(inBand(sg.ci));
      const m = measure(text, { size: stackFs });
      const home = rectAt(r.left + (r.width - m.width) / 2, r.top + (r.height - m.height) / 2, m.width, m.height);
      return withOverride({ id, text, key: id, role: "segment-label", color: COLORS.ink, candidates, home }, segOverride(sg));
    }),
  );
}

/** Each column's total beyond its outer end: up for a positive stack, down for a negative one. */
export function totalSpecs(L: Laid): LabelSpec[] {
  const { D, O, fs, b } = L;
  const { totalText } = labelTexts(D);
  return D.cols.flatMap((c, ci) => {
    const text = totalText(c);
    if (text === null) return [];
    const up = D.is100 || c.total >= 0;
    const r = L.colBox(ci);
    const tip = O.bar ? { x: up ? right(r) : r.left, y: b.centre(ci), r: 0 } : { x: b.centre(ci), y: up ? r.top : bottom(r), r: 0 };
    const dir = O.bar ? { x: up ? 1 : -1, y: 0 } : { x: 0, y: up ? -1 : 1 };
    const id = `t${ci}`;
    const spec = { id, text, key: id, role: "total", color: COLORS.ink, candidates: around(tip, oneLine(text, fs), L.frame, fs, [dir]) };
    return withOverride(spec, findOverride(D.state.labels, "total", c.label));
  });
}

/** A dashed line across the plot; its label at the end away from the category labels. */
export function valueLine(L: Laid): { marks: Mark[]; specs: LabelSpec[] } {
  const { O, s, plot } = L;
  const vl = L.D.state.valueLine;
  if (!vl || vl.value < s.min || vl.value > s.max) return { marks: [], specs: [] };
  const at = s.map(vl.value);
  const color = vl.color ?? COLORS.ink;
  const [u0, u1] = O.bar ? [plot.top, bottom(plot)] : [plot.left, right(plot)];
  const marks: Mark[] = [{ ...line(O.pt(u0, at), O.pt(u1, at), "value-line", { color, weight: STROKE.axis, dash: "dash" }, "value-line"), breaks: true }];
  if (!vl.label) return { marks, specs: [] };
  const m = measure(vl.label, { size: L.fs });
  const pad = em(L.fs, SPACE.pad);
  const box = (left: number, top: number, cost: number, align: Candidate["align"] = "center"): Candidate => ({ box: rectAt(left, top, m.width, m.height), text: m, align, cost });
  const candidates = O.bar
    ? [box(at - m.width / 2, plot.top - pad - m.height, 0), box(at + pad, plot.top, pad, "left"), box(at - pad - m.width, plot.top, pad, "right")]
    : [box(right(plot) - m.width, at - pad - m.height, 0, "right"), box(right(plot) - m.width, at + pad, pad, "right")];
  return { marks, specs: [{ id: "value-line", text: vl.label, key: "value-line", role: "value-line-label", color, candidates }] };
}

type Name = { s: Seg; name: string; m: Measured; rate?: Measured };

/**
 * Series names and each series' own CAGR, level with its segment: beside the last column, or names over the first bar.
 * Sized before docking, so the guide that holds them knows their extent.
 */
export function seriesNames(D: ColumnData, state: StackedColumnState, named: boolean, fs: number, room: number) {
  const style = { size: fs };
  const gap = em(fs, SPACE.gap);
  const anchor = D.bar ? D.cols[0] : D.cols.at(-1);
  const spec = !D.bar && !D.clustered ? state.cagrArrows.find((a) => a.seriesLabels) : undefined;
  const rates = new Map(spec ? D.barIdx.flatMap((si) => {
    const r = rate(D.cats, si, spec);
    return r === null ? [] : [[si, measure(fmtSignedPct(r, 0), style)] as const];
  }) : []);
  const rateW = rates.size ? Math.max(...[...rates.values()].map((m) => m.width)) + gap : 0;
  // All names share one size: the largest step at which every one fits.
  const segs = anchor ? anchor.segs.filter((sg) => named || rates.has(sg.si)) : [];
  const w = D.bar ? room / Math.max(1, segs.length) : room - gap - rateW;
  const text = (sg: Seg) => (named ? D.series[sg.si]!.name : "");
  const nameSize = sizesFor(fs).find((z) => segs.every((sg) => fit(text(sg), { size: z }, w, MAX_LABEL_LINES)?.size === z)) ?? sizesFor(fs).at(-1)!;
  const names: Name[] = segs.map((sg) => ({ s: sg, name: text(sg), m: measure(text(sg), { size: nameSize }, w), rate: rates.get(sg.si) }));
  /** The guide's thickness: across the names (a bar chart) or beside them. */
  const size = () => (!names.length ? 0 : D.bar ? Math.max(...names.map((x) => x.m.height)) + em(fs, SPACE.pad) : gap + rateW + Math.max(...names.map((x) => x.m.width)));
  return { anchor, names, rateW, size };
}

/**
 * The names and rates spread on the axis so none overlap, each on a leader when it moved far from its segment.
 * `slot` is the names' own guide slot, given when a value axis stands between them and the plot: they keep to it.
 */
export function nameSpecs(L: Laid, sn: ReturnType<typeof seriesNames>, topRoom: number, slot?: Rect): LabelSpec[] {
  const { D, fs, b, plot, frame } = L;
  const { anchor, names, rateW } = sn;
  if (!names.length || !anchor) return [];
  const bar = D.bar;
  const [pad, gap] = [em(fs, SPACE.pad), em(fs, SPACE.gap)];
  const ci = D.cols.indexOf(anchor);
  const want = names.map((x) => {
    const r = L.segBox(x.s);
    return { y: bar ? r.left + r.width / 2 : r.top + r.height / 2, h: bar ? x.m.width : Math.max(x.m.height, x.rate?.height ?? 0) };
  });
  const got = want.map((w) => ({ ...w }));
  spread([...got].sort((a, z) => a.y - z.y), bar ? clearance(fs).x : pad, bar ? frame.left : plot.top + topRoom, bar ? right(frame) : bottom(plot), bar ? clearance(fs).x : clearance(fs).y);
  const x0 = Math.max(b.start(ci) + b.width, slot ? slot.left : -Infinity) + gap;
  const above = (h: number) => Math.min(b.start(ci), slot ? bottom(slot) : Infinity) - pad - h;
  return names.flatMap((x, k) => {
    const y = got[k]!.y;
    const r = L.segBox(x.s);
    const far = Math.abs(y - want[k]!.y) > em(fs, SPACE.near);
    const leader = (box: Rect): [Pt, Pt] =>
      bar ? [{ x: want[k]!.y, y: r.top }, { x: y, y: bottom(box) }] : [{ x: right(r), y: want[k]!.y }, { x: box.left, y }];
    const cell = (id: string, text: string, m: Measured, box: Rect, first: boolean): LabelSpec => ({
      id, text, key: segKey(x.s), role: id.startsWith("rate") ? "series-cagr" : "series-name", color: COLORS.ink,
      candidates: [{ box, text: m, align: bar ? "center" : "left", cost: 0, ...(far && first ? { leader: leader(box) } : {}) }],
    });
    const out: LabelSpec[] = [];
    if (x.rate) out.push(cell(`rate${x.s.si}`, x.rate.lines.join(" "), x.rate, rectAt(x0, y - x.rate.height / 2, x.rate.width, x.rate.height), true));
    if (x.name) {
      const box = bar
        ? rectAt(y - x.m.width / 2, above(x.m.height), x.m.width, x.m.height)
        : rectAt(x0 + rateW, y - x.m.height / 2, x.m.width, x.m.height);
      out.push(cell(`name${x.s.si}`, x.name, x.m, box, !x.rate));
    }
    return out;
  });
}

/** Category names turned a quarter under the columns, each centred on its band: read upward (270) or downward (90). */
export function turnedCategories(texts: (string | null)[], angle: number, fs: number, slots: (plot: Rect) => [number, number][]) {
  const pad = em(fs, SPACE.pad);
  const longest = Math.max(0, ...texts.map((t) => (t == null ? 0 : measure(t, { size: fs }).width)));
  const guide: Guide = { side: "bottom", size: () => (longest ? pad + longest : 0) };
  const specs = (plot: Rect): LabelSpec[] =>
    slots(plot).flatMap(([a, z], i) => {
      const text = texts[i];
      if (text == null) return [];
      const m = fit(text, { size: fs }, Infinity, 1, z - a);
      const box = m && rectAt((a + z) / 2 - m.height / 2, bottom(plot) + pad, m.height, m.width);
      const align = angle === QUARTER_TURN ? "left" : "right";
      return [{ id: `cat${i}`, text, key: `cat${i}`, role: "category", color: COLORS.ink, candidates: m && box ? [{ box, text: m, align, cost: 0, rotation: angle }] : [] }];
    });
  return { guide, specs };
}
