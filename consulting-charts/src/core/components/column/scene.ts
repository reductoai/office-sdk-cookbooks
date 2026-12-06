// The column family as a scene: stacked, clustered and 100% columns or bars on a band scale.
import {
  type Domain, type Placed, type Dropped, type Guide, type LabelSpec, type Mark, type Pt, type Rect, type Reach,
  type Scale, type Scene, COLORS, EPS, SPACE, STROKE, axis, bottom, categoryAxis, em,
  fitEntries, fitSpan, fitTicks, breakUnder, labelMarks, legend, line, lineHeight, lineWidth, linear,
  measure, place, rectAt, right, scale, sizesFor, textMark, dock, MAX_ROUNDS, OFFICE, log, broken,
} from "../../chart/index.ts";
import { type UnitFormat, bridgeGaps, errorBarMarks, labelled, lineLabelSpecs, nativeMarker, seriesMarks, spanned } from "../lines.ts";
import { type Top, arrowMarks, arrowReaches, columnArrows } from "./arrows.ts";
import { arrowMark, categoryBreakMarks, cutMarks, withPills } from "./decor.ts";
import type { StackedColumnState } from "../column-state.ts";
import { findOverride } from "../labels.ts";
import { type Laid, orient, segKey } from "./frame.ts";
import { labelTexts, nameSpecs, segmentSpecs, seriesNames, totalSpecs, turnedCategories, valueLine } from "./labels.ts";
import { dataTable } from "./table.ts";
import { isDark } from "../../chart/theme.ts";
import { contains } from "../../chart/geom.ts";
import { dataDecimals, fmtVal, fontSizeOf } from "../shared.ts";
import { type Seg, columnData, legendOf } from "./data.ts";

/** A label that stands beyond a bar's end: it needs its extent of room past value `v`. */
type End = { ci: number; v: number; dir: 1 | -1; ext: number };

/** The chart laid out: its scene, and the geometry connectors attach to. */
export function columnLayout(state: StackedColumnState) {
  const D = columnData(state);
  const { cols, bar } = D;
  const O = orient(bar);
  const fs = fontSizeOf(state);
  const style = { size: fs };
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const [W, H] = [state.widthPt, state.heightPt];
  const frame = rectAt(0, 0, W, H);
  const sideMax = (W * (1 - SPACE.plotShare)) / 2;
  const n = Math.max(1, cols.length);
  const g = state.gapWidth == null ? null : Math.max(0, state.gapWidth) / 100;
  const inner = g === null ? SPACE.bandGap : g / (1 + g);
  const per = D.clustered ? Math.max(1, D.order.length) : 1;
  const bandsFor = (p: Rect) => O.bandsOf(p, n, inner);
  const segSpan = (b: ReturnType<typeof bandsFor>, s: Seg): [number, number] => {
    const w = b.width / per;
    const u = b.start(s.ci) + s.slot * w;
    return [u, u + w];
  };
  const { segText, totalText } = labelTexts(D);
  const totals: End[] = cols.flatMap((c, ci) => {
    const t = totalText(c);
    if (t === null) return [];
    const up = D.is100 || c.total >= 0;
    return [{ ci, v: up ? c.hi : c.lo, dir: up ? 1 : -1, ext: O.extent(measure(t, style)) + pad }];
  });
  // A cluster's values stand past their bar ends, all at the largest size at which each fits its bar's width.
  const clusterSegs = D.clustered ? cols.flatMap((c) => c.segs.filter((sg) => segText(sg))) : [];
  const clusterSize = (across: number) =>
    sizesFor(fs).find((size) => clusterSegs.every((sg) => (bar ? lineHeight(size) : lineWidth(segText(sg), { size })) <= across)) ?? sizesFor(fs).at(-1)!;
  // An error bar's end labels stand outward along the value axis, as a stack's total does.
  const index = (name: string) => D.series.findIndex((sr) => sr.name === name);
  const barEnds: End[] = (state.errorBars ?? []).flatMap((e) => {
    const pair = [index(e.from), index(e.to)];
    if (pair.some((si) => si < 0 || !D.series[si]!.labels || D.series[si]!.labels === "none")) return [];
    return D.cats.flatMap((c, ci) => {
      const [a, z] = pair.map((si) => c.values[si]);
      if (a == null || z == null) return [];
      return [Math.min(a, z), Math.max(a, z)].map((v, i): End => ({ ci, v, dir: i ? 1 : -1, ext: O.extent(measure(D.fmt(v), style)) + pad }));
    });
  });
  const clusterEnds = (size: number): End[] =>
    clusterSegs.map((sg) => ({ ci: sg.ci, v: sg.value < 0 ? sg.lo : sg.hi, dir: sg.value < 0 ? -1 : 1, ext: O.extent(measure(segText(sg), { size })) + pad }));

  // The value domains. Bars stand on zero (a dragged axis end only lengthens the axis); lines on the secondary axis,
  // and every line of a 100% chart, get their own.
  const onSec = (si: number) => D.is100 || (D.series[si]!.axis === "secondary" && state.secondaryAxis !== false);
  const lineVals = (sec: boolean) =>
    D.lines.filter((si) => onSec(si) === sec).flatMap((si) => D.cats.flatMap((c) => (c.values[si] == null ? [] : [c.values[si]!])));
  const hasBars = D.barIdx.length > 0;
  const netVals = D.nets.flatMap((si) => D.cats.flatMap((c) => (c.values[si] == null ? [] : [c.values[si]!])));
  const priVals = [...(hasBars ? cols.flatMap((c) => [c.lo, c.hi]) : []), ...lineVals(false), ...netVals];
  // What stands at each column for an arrow to clear: bar ends, their outward labels, points and net levels.
  const arrows = columnArrows(D, fs, bar, inner);
  const barHalf = (1 - inner) / 2;
  const pointsOf = (si: number) => {
    const shown = new Set(labelled(D.series[si]!.labels, D.cats.map((c) => c.values[si])));
    return D.cats.flatMap((c, ci) =>
      c.values[si] == null ? [] : ([1, -1] as const).map((dir) => ({ ci, v: c.values[si]!, ext: shown.has(ci) ? lineHeight(fs) + pad : 0, dir })),
    );
  };
  const topsFor = (size: number): Top[] => [
    ...cols.flatMap((c, ci) => [c, ...c.segs].flatMap((x) => [{ ci, v: x.hi, ext: 0, dir: 1 as const }, { ci, v: x.lo, ext: 0, dir: -1 as const }])),
    ...[...totals, ...clusterEnds(size)].map((e) => ({ ci: e.ci, v: e.v, ext: e.ext, dir: e.dir > 0 ? (1 as const) : (-1 as const) })),
    ...[...D.lines.filter((si) => !onSec(si)), ...D.nets].flatMap(pointsOf),
  ];
  const hundred = D.is100 && !bar && state.hundredMarker !== false && cols.length ? measure("100%", style) : null;
  const lo = priVals.length ? Math.min(...priVals) : 0;
  const hi = Math.max(lo + EPS, state.axisMax ?? lo, ...priVals);
  // Stacks do not add on a log axis, so only a cluster or a single series gets one.
  const isLog = !!state.logScale && !D.is100 && (D.clustered || D.order.length < 2) && cols.every((c) => c.segs.every((sg) => sg.value > 0)) && lineVals(false).every((v) => v > 0) && hi > 0;
  const logLo = Math.min(hi, ...cols.flatMap((c) => c.segs.map((sg) => sg.hi)), ...lineVals(false));
  const cut = state.valueBreak;
  const cutOk = !isLog && !D.is100 && !!cut && cut.to > cut.from && cut.from >= Math.max(0, lo) && cut.to < hi;
  // Two value axes show when lines have their own: one alone would leave the other scale unread.
  const showAxis = state.valueAxis ?? (!hasBars || lineVals(true).length > 0);
  const ticked = showAxis || !!state.gridlines;
  const unit2: UnitFormat = { ...state.secondaryUnit, decimals: state.secondaryUnit?.decimals ?? dataDecimals(lineVals(true)) };
  const tickText = (v: number, d: Domain) =>
    D.is100 ? fmtVal(v * 100, "", "%", Math.max(0, d.decimals - 2)) : fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", d.decimals);
  const tickText2 = (v: number, d: Domain) => fmtVal(v, unit2.prefix ?? "", unit2.suffix ?? "", d.decimals);
  const extentOf = (text: (v: number, d: Domain) => string) => (d: Domain) =>
    bar ? Math.max(0, ...d.ticks.map((v) => lineWidth(text(v, d), style))) : lineHeight(fs);
  const space = em(fs, SPACE.tickSpace);
  // On a log axis a bar's foot (zero) stands at the axis's low end.
  const clamped = (d: Domain): Domain => ({ ...d, t: (v) => Math.log10(Math.max(v, d.min)) });
  const make = (len: number) => (k: number): Domain =>
    isLog
      ? clamped(log(logLo, hi, { max: state.axisMax }))
      : cutOk
        ? broken(lo, hi, cut!, k, len, em(fs, SPACE.breakGap))
        : linear(lo, hi, k, { zero: true, min: hasBars ? undefined : state.axisMin, max: state.axisMax == null ? undefined : hi, step: state.majorUnit });
  const domainFor = (len: number): Domain =>
    ticked
      ? fitTicks(make(len), len, extentOf(tickText), space)
      : isLog
        ? make(len)(1)
        : cutOk
          ? { ...make(len)(1), min: lo, max: hi }
          : { min: lo, max: hi, ticks: [], decimals: 0, t: (v) => v };
  const v2 = lineVals(true);
  const hi2 = Math.max(state.secondaryAxisMax ?? -Infinity, ...v2);
  const domain2 = (len: number): Domain | null =>
    v2.length ? fitTicks((k) => linear(Math.min(...v2), hi2, k, { zero: true, min: state.secondaryAxisMin, max: state.secondaryAxisMax == null ? undefined : hi2 }), len, extentOf(tickText2), space) : null;

  // The steepest scale that keeps the domain and every label past a bar end inside the plot.
  let cache: { key: string; s: Scale; s2: Scale | null; size: number; k: number; base: number; t: (v: number) => number; tops: Top[]; arrowsFit: boolean } | null = null;
  const fitOf = (p: Rect) => {
    const key = [p.left, p.top, p.width, p.height].join();
    if (cache?.key === key) return cache;
    const size = clusterSize(bandsFor(p).width / per);
    // A cut's gap is in points, so its domain depends on the length the axis gets: iterate to that length.
    let [len, d, k, base, arrowsFit] = [O.len(p), domainFor(O.len(p)), 0, 0, true];
    for (let round = 0; round < MAX_ROUNDS; round++) {
      d = domainFor(len);
      const ends = (dir: number): Reach[] => [d.min, d.max].map((v) => ({ a: dir * d.t(v), b: 0 }));
      const [fwd, back] = [ends(1), ends(-1)];
      for (const e of [...totals, ...clusterEnds(size), ...barEnds]) (e.dir > 0 ? fwd : back).push({ a: e.dir * d.t(e.v), b: e.ext });
      if (hundred) fwd.push({ a: d.t(1), b: hundred.height / 2 });
      const reach = arrowReaches(arrows, topsFor(size), d.t, fs, barHalf);
      // When the arrows cannot fit, they drop; when the labels past the bar ends cannot either, the bars take the plot.
      const tiers = [[[...back, ...reach.filter((r) => r.dir < 0)], [...fwd, ...reach.filter((r) => r.dir > 0)]], [back, fwd], [ends(-1), ends(1)]];
      const found = tiers.findIndex(([b, f]) => fitSpan(b!, f!, O.len(p)) > 0);
      const tier = found < 0 ? tiers.length - 1 : found;
      const [bk, fw] = tiers[tier]!;
      arrowsFit = tier === 0;
      k = fitSpan(bk!, fw!, O.len(p));
      base = Math.max(...bk!.map((r) => r.a * k + r.b));
      const next = k * (d.t(d.max) - d.t(d.min));
      if (!d.cut || Math.abs(next - len) < 0.5) break;
      len = next;
    }
    const at = (v: number) => O.edge(p) + O.sign * (base + k * d.t(v));
    const d2 = domain2(len);
    cache = { key, s: scale(d, at(d.min), at(d.max)), s2: d2 && scale(d2, at(d.min), at(d.max)), size, k, base, t: d.t, tops: topsFor(size), arrowsFit };
    return cache;
  };

  // Guides: category labels, the value axis, a legend or the series names.
  const catTexts = cols.map((c) => {
    const o = findOverride(state.labels, undefined, c.label, "category");
    return o?.hidden ? null : (o?.text ?? c.label);
  });
  const catSlots = (p: Rect) => cols.map((_c, i) => bandsFor(p).slot(i));
  const angle = state.categoryLabelAngle;
  const categories = !bar && angle ? turnedCategories(catTexts, angle, fs, catSlots) : categoryAxis({
    side: bar ? "left" : "bottom",
    texts: catTexts,
    slots: catSlots,
    fontSize: fs,
    // A line's marker may sit on the baseline: the labels clear it.
    gap: em(fs, SPACE.pad) + (D.lines.some((si) => (D.series[si]!.marker ?? "none") !== "none") ? OFFICE.lineMarkerSize / 2 : 0),
    role: "category",
    ...(bar ? { maxWidth: sideMax, align: "near" as const } : {}),
  });
  const hasSec = fitOf(frame).s2 !== null;
  const end = state.axisSide === "end" && !hasSec;
  const valueAxis = axis({
    side: bar ? (end ? "top" : "bottom") : end ? "right" : "left",
    scaleFor: (p) => fitOf(p).s,
    format: (v, s) => tickText(v, s),
    fontSize: fs,
    ticks: state.tickMarks !== false,
  });
  const secondAxis = axis({ side: bar ? "top" : "right", scaleFor: (p) => fitOf(p).s2 ?? fitOf(p).s, format: tickText2, fontSize: fs, ticks: state.tickMarks !== false });
  const legendPos = legendOf(state).at;
  const visual = !bar && !D.clustered ? [...D.order].reverse() : D.order;
  const unnamed = spanned(D.series, state.errorBars ?? []);
  const items = [...visual, ...D.lines.filter((si) => !unnamed.has(si))].map((si) => ({ text: D.series[si]!.name, color: D.series[si]!.color, swatch: "square" as const }));
  const key = legendPos === "right" ? legend(items, fs, sideMax - gap) : legend(items, fs, W, true);
  const sn = seriesNames(D, state, legendPos === "series", fs, bar ? W : sideMax);
  const table = dataTable(D, fs, sideMax);
  const hundredW = hundred ? pad + em(fs, SPACE.near) + pad + hundred.width : 0;
  const title = state.axisTitle ? measure(state.axisTitle, style, sideMax) : null;
  // The legend and the series names never show together, so they share a layer. The axis title
  // stands above all that is over the plot: tick labels at the top, or their overhang.
  const overTop = (p: Rect) =>
    bar ? 0 : Math.max(showAxis ? valueAxis.guide.overhang!(p)[0] : 0, hasSec ? secondAxis.guide.overhang!(p)[0] : 0);
  const keyOnTop = legendPos === "top" && items.length > 0;
  const titleGuide: Guide = { side: "top", layer: 2, size: (p) => (title ? title.height + pad + (keyOnTop ? 0 : overTop(p)) : 0) };
  const snGuide: Guide = bar
    ? { side: "top", layer: 1, size: sn.size }
    : { side: "right", layer: 1, size: () => Math.max(hundredW, sn.size()) };
  const guides: Guide[] = [
    categories.guide,
    ...(showAxis ? [valueAxis.guide] : []),
    ...(hasSec ? [secondAxis.guide] : []),
    titleGuide,
    snGuide,
    legendPos === "right"
      ? { side: "right", layer: 1, size: () => gap + key.width }
      : { side: legendPos === "bottom" ? "bottom" : "top", layer: 1, size: (p) => (keyOnTop ? key.height + gap + overTop(p) : legendPos === "bottom" ? key.height + gap : 0) },
  ];
  const legendGuide = guides.at(-1)!;
  guides.push(...table.guides);
  const { plot, slots } = dock(frame, guides, pad);
  const { s, s2, size: clusterFs, k, base, t, tops, arrowsFit } = fitOf(plot);
  const b = bandsFor(plot);
  const segBox = (sg: Seg) => {
    const [u0, u1] = segSpan(b, sg);
    return O.box(u0, u1, s.map(sg.lo), s.map(sg.hi));
  };
  const colBox = (ci: number) => O.box(b.start(ci), b.start(ci) + b.width, s.map(cols[ci]!.lo), s.map(cols[ci]!.hi));

  const marks: Mark[] = [];
  const dropped: Dropped[] = [];
  const [u0, u1] = bar ? [plot.top, bottom(plot)] : [plot.left, right(plot)];
  if (state.gridlines && !D.is100)
    for (const v of s.ticks.filter((v) => v !== 0))
      marks.push({ ...line(O.pt(u0, s.map(v)), O.pt(u1, s.map(v)), "gridline", { color: COLORS.grid, weight: STROKE.grid }), obstacle: "none" });
  const fillOf = (sg: Seg) => D.series[sg.si]!.color;
  const drawn: Mark[] = cols.flatMap((c) => c.segs.map((sg): Mark => ({ kind: "rect", role: "bar", key: segKey(sg), rect: segBox(sg), fill: fillOf(sg) })));
  const [p0, p1] = bar ? [plot.left, right(plot)] : [bottom(plot), plot.top];
  // Lines: native in a column chart, drawn on a bar chart (Office cannot run a line down a bar chart).
  const scaleOf = (si: number) => (onSec(si) && s2 ? s2 : s);
  const point = (si: number, ci: number): Pt | null => {
    const v = D.cats[ci]!.values[si];
    return v == null ? null : O.pt(b.centre(ci), scaleOf(si).map(v));
  };
  const linePts = new Map(D.lines.map((si) => {
    const pts = cols.map((_c, ci) => point(si, ci));
    return [si, state.interpolate ? bridgeGaps(pts) : pts] as const;
  }));
  const lineMarks = D.lines.flatMap((si) => seriesMarks(D.series[si]!, si, linePts.get(si)!, true));
  // The native chart is given axis coordinates from the bars' foot, so log and cut axes plot as linear ones.
  const foot = s.t(0);
  const native = (t: number) => t - foot;
  const plotted = (v: number) => s.t(v) - foot;
  if (hasBars || !bar) marks.push({
    kind: "native",
    role: "bars",
    plot,
    chart: {
      type: "bars",
      categories: cols.map((c) => c.label),
      series: D.order.map((si) => ({
        name: D.series[si]!.name,
        color: D.series[si]!.color,
        values: cols.map((c) => {
          const sg = c.segs.find((x) => x.si === si);
          return sg ? Math.sign(sg.value) * (s.t(sg.hi) - s.t(sg.lo)) : 0;
        }),
      })),
      options: {
        type: `${bar ? "Bar" : "Column"}${D.clustered ? "Clustered" : "Stacked"}`,
        min: native(s.invertT(p0)),
        max: native(s.invertT(p1)),
        gapWidth: (inner / (1 - inner)) * per * 100,
        reverseCategories: bar,
        interpolate: state.interpolate,
        ...(bar ? {} : {
          lines: D.lines.map((si) => {
            const sr = D.series[si]!;
            const sec = onSec(si) && !!s2;
            const values = D.cats.map((c) => (c.values[si] == null ? null : sec ? c.values[si]! : plotted(c.values[si]!)));
            const look = { marker: nativeMarker(sr), markerSize: OFFICE.lineMarkerSize, dash: sr.lineStyle === "dash", smooth: sr.smooth };
            return { name: sr.name, values, color: sr.color, secondary: sec, weight: sr.lineStyle === "none" ? 0 : STROKE.series, ...look };
          }),
          ...(s2 ? { secondary: [s2.invertT(p0), s2.invertT(p1)] as [number, number] } : {}),
        }),
      },
    },
    drawn: bar ? drawn : [...drawn, ...lineMarks],
  });
  marks.push(...cutMarks(s, cols.map((c, ci) => ({ u0: b.start(ci), u1: b.start(ci) + b.width, lo: c.lo, hi: c.hi })), fs, O.pt));
  const breaks = (state.categoryBreaks ?? []).map((l) => cols.findIndex((c) => c.label === l)).filter((i) => i > 0);
  marks.push(...categoryBreakMarks(breaks.map((i) => b.start(i) - (b.step - b.width) / 2), s.map(0), fs, O.pt, bar));
  if (bar) marks.push(...lineMarks);
  marks.push(...errorBarMarks(D.series, state.errorBars ?? [], point, cols.length, bar));
  // Net lines: a level across each column, joined by connectors or as steps between the columns' gaps.
  const half = (b.step - b.width) / 2;
  for (const si of D.nets) {
    const sr = D.series[si]!;
    const join = sr.netJoin ?? "none";
    const stroke = { color: sr.color, weight: STROKE.series, ...((sr.lineStyle ?? "dash") === "dash" ? { dash: "dash" as const } : {}) };
    const levels = cols.map((_c, ci) => {
      const v = D.cats[ci]!.values[si];
      const out = join === "step" ? half : 0;
      return v == null ? null : { a0: b.start(ci) - (ci ? out : 0), a1: b.start(ci) + b.width + (ci < n - 1 ? out : 0), p: s.map(v) };
    });
    levels.forEach((l, ci) => {
      if (!l) return;
      marks.push(line(O.pt(l.a0, l.p), O.pt(l.a1, l.p), "net", stroke, `net${si}`));
      const nx = levels[ci + 1];
      if (nx && join !== "none") marks.push(line(O.pt(l.a1, l.p), O.pt(nx.a0, nx.p), "net", stroke, `net${si}`));
    });
  }
  // Connectors join each segment's outer edge to the same series' in the next column.
  if (state.showConnectors && !D.clustered)
    cols.slice(1).forEach((c, k0) => {
      for (const sg of c.segs) {
        const prev = cols[k0]!.segs.find((x) => x.si === sg.si && Math.sign(x.value) === Math.sign(sg.value));
        const edge = (x: Seg) => s.map(x.value < 0 ? x.lo : x.hi);
        if (prev) marks.push(line(O.pt(b.start(k0) + b.width, edge(prev)), O.pt(b.start(k0 + 1), edge(sg)), "connector", { color: COLORS.muted, weight: STROKE.leader, dash: "dash" }));
      }
    });
  const shown = arrowsFit ? arrows : [];
  dropped.push(...arrows.filter((a) => !shown.includes(a)).map((a) => ({ text: a.text, box: plot, reason: "no room for the arrow" })));
  const arrowed = arrowMarks(shown, tops, t, k, base, (e, o) => O.pt(b.centre(0) + e.u * b.step, O.edge(plot) + O.sign * o), fs, barHalf);
  marks.push(...arrowed.marks);
  // A 100% chart's arrow at the full height, right of the last column.
  const hundredAt = hundred && { x: b.start(n - 1) + b.width + pad, y: s.map(1) };
  if (hundredAt) marks.push(arrowMark({ x: hundredAt.x + em(fs, SPACE.near), y: hundredAt.y }, hundredAt, "hundred"));
  // Text never sits across the baseline: zero, or the axis end nearer it when the axis leaves zero out.
  const zero = s.map(Math.min(Math.max(0, s.min), s.max));
  marks.push({ ...line(O.pt(u0, zero), O.pt(u1, zero), "baseline"), obstacle: "hard" });
  if (showAxis) marks.push(...valueAxis.marks(plot));
  if (hasSec) marks.push(...secondAxis.marks(plot));
  if (title) {
    const x = (bar ? end : !end) ? plot.left : right(plot);
    const ax = x === plot.left ? 0 : 1;
    marks.push(textMark(title, { x, y: slots[guides.indexOf(titleGuide)]!.top }, ax, 0, { color: COLORS.ink, align: ax ? "right" : "left" }, "axis-title"));
  }
  if (items.length && (legendPos === "right" || legendPos === "top" || legendPos === "bottom")) {
    const slot = slots[guides.indexOf(legendGuide)]!;
    const at = legendPos === "right" ? { x: slot.left + gap, y: plot.top } : { x: plot.left, y: legendPos === "top" ? slot.top : slot.top + gap };
    const entries = fitEntries(key.marks(at), frame, "no room in the legend");
    marks.push(...entries.marks);
    dropped.push(...entries.dropped);
  }

  // Labels: segment values, totals, category and series names, all placed in one call.
  const L: Laid = { D, O, fs, frame, plot, b, s, segBox, colBox };
  const specs: LabelSpec[] = [...segmentSpecs(L, clusterFs), ...totalSpecs(L)];
  specs.push(...categories.specs(plot), ...arrowed.specs);
  if (hundred && hundredAt) {
    const box = rectAt(hundredAt.x + em(fs, SPACE.near) + pad, hundredAt.y - hundred.height / 2, hundred.width, hundred.height);
    specs.push({ id: "hundred", text: "100%", key: "hundred", role: "hundred-marker", color: COLORS.ink, candidates: [{ box, text: hundred, align: "left", cost: 0 }] });
  }
  const lineSpecs = lineLabelSpecs({
    // Point labels keep off the category axis's side of the plot.
    state, lines: [...D.lines, ...D.nets], fs,
    bounds: bar ? rectAt(plot.left, frame.top, right(frame) - plot.left, frame.height) : rectAt(frame.left, frame.top, frame.width, bottom(plot) - frame.top),
    point: (si, ci) => linePts.get(si)?.[ci] ?? (D.cats[ci]!.values[si] == null ? null : O.pt(b.centre(ci), s.map(D.cats[ci]!.values[si]!))),
    unitOf: (si) => (onSec(si) && s2 ? unit2 : D.unit),
  });
  // A line crossing the columns may label a point inside a column, wholly on it and in its text colour; the
  // column's own labels stay clear (no text on text), and a spot across a column's edge stays blocked.
  const segs = cols.flatMap((c) => c.segs);
  const onColumn = (box: Rect) => segs.find((sg) => contains(segBox(sg), box));
  specs.push(...lineSpecs.map((sp) => ({
    ...sp,
    candidates: sp.candidates.flatMap((c) => {
      const sg = onColumn(c.box);
      return sg ? [{ ...c, on: segKey(sg), color: isDark(fillOf(sg)) ? COLORS.onDark : COLORS.ink }] : [c];
    }),
  })));
  const vline = valueLine(L);
  const rows = table.draw(L, slots[guides.indexOf(table.guides[0]!)]!);
  marks.push(...vline.marks, ...rows.marks);
  // A value axis on the names' side (right of columns, over bars) stands between them and the plot.
  const farAxis = hasSec ? secondAxis.guide : end && showAxis ? valueAxis.guide : null;
  const snSlot = farAxis ? slots[guides.indexOf(snGuide)] : undefined;
  specs.push(...vline.specs, ...rows.specs, ...nameSpecs(L, sn, hundred ? hundred.height : 0, snSlot));
  const placement = place(specs, marks, frame, fs);
  const isPill = (p: Placed) => arrowed.pills.has(p.spec.id);
  const all = [...withPills(marks, placement.placed.filter(isPill), arrowed.pills), ...labelMarks({ placed: placement.placed.filter((p) => !isPill(p)), dropped: [] })];
  const scene: Scene = { width: W, height: H, marks: breakUnder(all, placement), dropped: [...dropped, ...placement.dropped] };
  return { scene, L, linePts };
}

export const columnScene = (state: StackedColumnState): Scene => columnLayout(state).scene;

