import { DAY_MS, parseDay } from "../chart/scale.ts";
import { planLayers, type LayerDefinition } from "../chart/layers.ts";
import { annotations } from "./annotations.ts";
import { overlayGuides } from "../chart/overlay.ts";
import { isDark } from "../chart/theme.ts";
import {
  type Candidate, type Disc, type Domain, type Dropped, type Guide, type LabelSpec, type Mark, type Measured, type Pt,
  type Rect, type Scale, type Scene, AXIS_STROKE, COLORS, OFFICE, SPACE, STROKE, around, bottom, breakMarks, broken,
  categoryAxis, clearance, slotsOf, centred, dock, EPS, MAX_ROUNDS, em, fitEntries, fitTicks, axis, breakUnder, labelMarks,
  LABEL_COST, MAX_LABEL_LINES, fit, labelShapes, legend, lineHeight, linear, log, measure, place, rectAt, right,
  scale, sizesFor, spread, textMark,
  contains, shapeMeetsRect, shapesOf,
} from "../chart/index.ts";
import { type UnitFormat, type CagrArrowSpec, type StackedColumnState, layoutOf, orderedColumns } from "./column-state.ts";
import type { NativeLineSeries } from "../chart/native.ts";
import { cagrOf, cagrText, dataDecimals, fmtSignedPct, fmtVal, fontSizeOf } from "./shared.ts";

export {
  ErrorBarSpec,
  LineStyle,
  MarkerShape,
  PointLabels,
  SeriesSpec,
  UnitFormat,
} from "./column-state.ts";
import { formatted, isLine, isNet, isTable, labelled, lineLabelSpecs, numericCategories, overridden, overrideFor, prepareSeries, spanned } from "./series.ts";
export * from "./series.ts";

/** A line or area chart: no columns, upright. The column chart draws the rest. */
/** A line or area chart's legend: as asked, else series names when there is more than one series. */
export const lineLegend = (s: StackedColumnState) => s.legendPosition ?? (s.series.length < 2 ? "none" : "series");

export const isLineChart = (s: StackedColumnState) =>
  Boolean(s.area) || (s.orientation !== "bar" && s.series.length > 0 && s.series.every(isLine));

type Band = { top: number; bot: number };

/** A line or area chart as a scene: native series on a pinned plot, kernel axes, labels placed in one call. */
export function lineScene(state: StackedColumnState, extras: readonly LayerDefinition[] = []): Scene {
  const fs = fontSizeOf(state);
  const [W, H] = [state.widthPt, state.heightPt];
  const frame = rectAt(0, 0, W, H);
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const sideMax = (W * (1 - SPACE.plotShare)) / 2;
  const area = Boolean(state.area);
  const cols = orderedColumns(state);
  const n = cols.length;
  const layers = planLayers(cols.map(c => c.label), false, frame, fs, [...annotations(state, false), ...extras]);
  const series = state.series;
  const areaIdx = area ? series.flatMap((s, i) => (isLine(s) || isNet(s) || isTable(s) ? [] : [i])) : [];
  // Only areas take shares: lines alone keep their values.
  const is100 = areaIdx.length > 0 && layoutOf(state) === "100%";
  // Bottom of the stack first: the first row goes on top unless the order is reversed.
  const stack = state.segmentOrder === "reverse" ? areaIdx : [...areaIdx].reverse();
  const lines = series.flatMap((s, i) => (isLine(s) ? [i] : []));
  const traces = prepareSeries(state, cols, lines, is100);
  const { onSec } = traces;
  const primaryValues = [...traces.primary, ...layers.primary];
  const secondaryValues = [...traces.secondary, ...layers.secondary];
  const legendPos = lineLegend(state);

  // Values as plotted: an area's share of its category on a 100% chart, never below zero; a line's own value.
  const raw = (si: number, ci: number) => cols[ci]!.values[si];
  const totals = cols.map((c) => areaIdx.reduce((a, si) => a + Math.max(0, c.values[si] ?? 0), 0));
  const denom = (ci: number) => (cols[ci]!.hundred ?? 0) > 0 ? cols[ci]!.hundred! : totals[ci]! || 1;
  const plotted = (si: number, ci: number) => {
    const v = Math.max(0, raw(si, ci) ?? 0);
    return is100 ? v / denom(ci) : v;
  };
  const bands = cols.map((_c, ci) => {
    const out: Record<number, Band> = {};
    let base = 0;
    for (const si of stack) out[si] = { bot: base, top: (base += plotted(si, ci)) };
    return out;
  });

  // CAGR arrows over the area's top or a line, for a value-to-y map.
  const arrowsWith = (plot: Rect, yv: (si: number, v: number) => number) =>
    is100 ? [] : cagrArrows(state, cols, xs(plot), area ? (ci) => yv(-1, totals[ci]!) : null, lines, yv, fs);
  const unit = { prefix: state.unitPrefix ?? "", suffix: state.unitSuffix ?? "", decimals: state.decimals ?? dataDecimals(cols.flatMap((c) => c.values)) };
  const unit2 = { ...state.secondaryUnit, decimals: state.secondaryUnit?.decimals ?? dataDecimals(secondaryValues) };
  const pct = (v: number, decimals = 0) => fmtVal(v * 100, "", "%", decimals);
  const tickFmt = (u: UnitFormat, percent: boolean) => (v: number, s: Scale) =>
    percent ? pct(v, Math.max(0, s.decimals - 2)) : fmtVal(v, u.prefix ?? "", u.suffix ?? "", s.decimals);

  // A value break cuts the axis of a line chart; an area stacks natively, so it cannot be cut.
  const brk = !area && !state.logScale && state.valueBreak ? state.valueBreak : null;
  const breakGap = em(fs, SPACE.breakGap);
  // Domains: the most ticks whose labels keep a line of space between them.
  const space = em(fs, SPACE.tickSpace);
  const domainFor = (plot: Rect, primary: boolean): Domain => {
    const len = plot.height;
    const vs = primary ? [...(area ? totals : []), ...primaryValues] : secondaryValues;
    let [lo, hi] = vs.length ? [Math.min(...vs), Math.max(...vs)] : [0, 1];
    // An area fills down to the axis, so its axis starts at zero.
    if (primary && area) lo = Math.min(lo, 0);
    const fixed = primary
      ? { min: state.axisMin, max: state.axisMax }
      : { min: state.secondaryAxisMin, max: state.secondaryAxisMax === undefined ? undefined : Math.max(state.secondaryAxisMax, hi) };
    const make = (k: number) =>
      primary && is100
        ? linear(0, 1, k, { min: 0, max: 1, step: state.majorUnit })
        : primary && state.logScale && !area && lo > 0
          ? log(lo, hi, fixed)
          : primary && brk
            ? broken(lo, hi, brk, k, len, breakGap)
            : linear(lo, hi, k, { zero: lo >= 0, ...fixed, ...(primary ? { step: state.majorUnit } : {}) });
    const ticked = () => fitTicks(make, len, () => lineHeight(fs), space);
    let d = ticked();
    // Raise the top until every CAGR arrow and its pill fit under it.
    for (let round = 0; primary && round < MAX_ROUNDS && !is100 && !d.log; round++) {
      const sc = scale(d, bottom(plot), plot.top);
      const over = Math.max(0, ...arrowsWith(plot, (si, v) => sc.map(v)).map((a) => plot.top - a.top));
      if (over <= EPS || fixed.max !== undefined) break;
      hi = Math.max(hi, d.max) + (over * (d.max - d.min)) / len;
      d = ticked();
    }
    return d;
  };
  let cache: { key: string; y: Scale; y2: Scale | null } | null = null;
  const scales = (plot: Rect) => {
    const key = [plot.top, plot.height].join();
    if (cache?.key !== key) {
      const [r0, r1] = [bottom(plot), plot.top];
      const y2 = secondaryValues.length || lines.some(onSec) ? scale(domainFor(plot, false), r0, r1) : null;
      cache = { key, y: scale(domainFor(plot, true), r0, r1), y2 };
    }
    return cache;
  };
  const yOf = (plot: Rect, si: number, v: number) => {
    const s = scales(plot);
    return (isLine(series[si]) && onSec(si) && s.y2 ? s.y2 : s.y).map(v);
  };

  // Categories: an area runs edge to edge, lines sit mid-slot; numbers (years) are spaced by value.
  const numeric = state.dateAxis ? cols.map(c=>(parseDay(c.label)-parseDay(cols[0]!.label))/DAY_MS) : area ? null : numericCategories({ bar: false, order: [], columns: cols });
  const xs = (plot: Rect) =>
    cols.map((_c, i) => {
      if (area) return n > 1 ? plot.left + (i * plot.width) / (n - 1) : plot.left + plot.width / 2;
      const slot = plot.width / Math.max(1, n);
      const t = numeric ? (numeric[i]! - numeric[0]!) / (numeric[n - 1]! - numeric[0]!) : i / Math.max(1, n - 1);
      return n > 1 ? plot.left + slot / 2 + t * (plot.width - slot) : plot.left + plot.width / 2;
    });

  const showAxis = state.valueAxis ?? true;
  const hasSec = scales(frame).y2 !== null;
  const ySide = state.axisSide === "end" && !hasSec ? "right" : "left";
  const yAxis = axis({ side: ySide, fontSize: fs, scaleFor: (p) => scales(p).y, format: tickFmt(unit, is100) });
  const y2Axis = axis({ side: "right", fontSize: fs, scaleFor: (p) => scales(p).y2 ?? scales(p).y, format: tickFmt(unit2, false) });
  // An area's edge categories reach under the value labels: they keep below those labels' overhang.
  const under = (p: Rect) => SPACE.tick + Math.max(showAxis ? yAxis.guide.overhang!(p)[1] : 0, hasSec ? y2Axis.guide.overhang!(p)[1] : 0);
  const xAxis = categoryAxis({
    side: "bottom",
    texts: cols.map((c) => c.label),
    keys: cols.map((_c, i) => `category:${i}`),
    slots: (p) => slotsOf(xs(p), [p.left, right(p)]),
    fontSize: fs,
    role: "category-label",
    gap: (p) => Math.max(SPACE.tick + em(fs, SPACE.pad), area ? under(p) : 0),
  });

  // Series names right of the plot, level with their ends; a Series CAGR column between plot and names.
  const skip = spanned(series, state.errorBars ?? []);
  const cagrSpec = area ? state.cagrArrows.find((a) => a.seriesLabels) : undefined;
  const rates = new Map(
    cagrSpec ? stack.flatMap((si) => { const r = rate(cols, si, cagrSpec); return r === null ? [] : [[si, r] as const]; }) : [],
  );
  const named = legendPos === "series" ? [...stack, ...lines].filter((si) => !skip.has(si)) : [];
  // A named line's last-point label joins its name's row, in a column before it.
  const lastLabel = new Map(
    named.flatMap((si) => {
      const s = series[si]!;
      const ci = isLine(s) ? labelled(s.labels, cols.map((c) => c.values[si])).at(-1) : undefined;
      if (ci === undefined) return [];
      const o = overrideFor(state.labels, s.name, cols[ci]!.label);
      if (o?.hidden || o?.dx || o?.dy) return [];
      return [[si, { ci, text: formatted(raw(si, ci)!, onSec(si) && hasSec ? unit2 : unit, o) }] as const];
    }),
  );
  // The name rows share one size: the largest at which every name fits its column in two lines and all stack in the frame.
  const rowsAt = (size: number) => {
    const widest = (ts: string[]) => (ts.length ? Math.max(...ts.map((t) => measure(t, { size }).width)) + gap : 0);
    const valCol = widest([...lastLabel.values()].map((l) => l.text));
    const rateCol = widest([...rates.values()].map((r) => fmtSignedPct(r)));
    const room = sideMax - gap - valCol - rateCol;
    const fits = named.map((si) => fit(series[si]!.name, { size }, room, MAX_LABEL_LINES));
    const ok = fits.every(Boolean) && fits.reduce((h, m) => h + m!.height + pad, 0) <= H;
    return { size, valCol, rateCol, ok, names: new Map(named.map((si) => [si, measure(series[si]!.name, { size }, room)])) };
  };
  const nameRows = sizesFor(fs).map(rowsAt).find((r) => r.ok) ?? rowsAt(sizesFor(fs).at(-1)!);
  const { valCol, rateCol, names } = nameRows;
  const nameW = Math.max(0, ...[...names.values()].map((m) => m.width));

  const items = [...stack].reverse().concat(lines).filter((si) => !skip.has(si)).map((si) => ({ text: series[si]!.name, color: series[si]!.color, swatch: "square" as const }));
  const flowLegend = legend(items, fs, W, true);
  const colLegend = legend(items, fs, sideMax - gap);
  const title = state.axisTitle ? measure(state.axisTitle, { size: fs }, sideMax) : null;
  // The axis title stands above the top tick labels.
  const titleDrop = (p: Rect) => Math.max(showAxis ? yAxis.guide.overhang!(p)[0] : 0, hasSec ? y2Axis.guide.overhang!(p)[0] : 0);
  const nameGuide: Guide = { side: "right", layer: 1, size: () => (named.length ? gap + valCol + rateCol + nameW : 0) };
  const legendGuide: Guide =
    legendPos === "top" || legendPos === "bottom"
      ? { side: legendPos, layer: 2, size: () => flowLegend.height + gap }
      : { side: "right", layer: 2, size: () => (legendPos === "right" ? gap + colLegend.width : 0) };
  const guides = overlayGuides([layers], [
    xAxis.guide,
    ...(showAxis ? [yAxis.guide] : []),
    ...(hasSec ? [y2Axis.guide] : []),
    nameGuide,
    { side: "top", size: (p) => titleDrop(p) + (title ? title.height + pad : 0) },
    legendGuide,
  ]);
  const docked = dock(frame, guides, pad);
  const slotOf = (g: Guide) => docked.slots[guides.indexOf(g)]!;
  const plot = docked.plot;
  const { y, y2 } = scales(plot);
  const x = xs(plot);
  const marks: Mark[] = [];
  const dropped: Dropped[] = [];

  if (state.gridlines && !is100)
    for (const v of y.ticks.slice(1))
      marks.push({ kind: "line", role: "gridline", seg: [{ x: plot.left, y: y.map(v) }, { x: right(plot), y: y.map(v) }], stroke: { color: COLORS.grid, weight: STROKE.grid } });

  // The native chart and what it draws: each area's top edge (soft) and each line with its markers.
  const trace = traces.layout({
    primary: y, secondary: y2, project: (ci, py) => ({ x: x[ci]!, y: py }),
    nativeValue: v => y.log ? v : y.t(v),
  });
  // As PowerPoint draws them: the plot clips a stack over a fixed axis top.
  const edgeY = (si: number, ci: number, which: keyof Band) => Math.max(plot.top, Math.min(bottom(plot), y.map(bands[ci]![si]![which])));
  const drawn: Mark[] = [
    ...stack.map((si): Mark => {
      const edge = (k: keyof Band) => x.map((px, ci) => ({ x: px, y: edgeY(si, ci, k) }));
      return { kind: "path", role: "area", key: "area:" + si, obstacle: "hard", fill: series[si]!.color, points: [...edge("top"), ...edge("bot").reverse()] };
    }),
    ...trace.marks,
  ];
  const nativeSeries: NativeLineSeries[] = [
    ...stack.map((si) => ({ name: series[si]!.name, values: cols.map((_c, ci) => plotted(si, ci)), color: series[si]!.color, area: true })),
    ...trace.native,
  ];
  const ends = (s: Scale): [number, number] => [s.log ? s.min : s.t(s.min), s.log ? s.max : s.t(s.max)];
  const { intervals } = trace;
  // Native plot backgrounds are transparent. Put point estimates over their intervals.
  if (!area) marks.push(...intervals);
  marks.push({
    kind: "native",
    role: "chart",
    plot,
    chart: {
      type: "lines",
      series: nativeSeries,
      options: {
        categories: cols.map((c) => c.label),
        edges: area,
        primary: ends(y),
        ...(y2 ? { secondary: ends(y2) } : {}),
        ...(numeric ? { x: { values: numeric, ...xRange(numeric, plot, x) } } : {}),
        interpolate: state.interpolate,
        log: !!y.log,
      },
    },
    drawn,
  });

  // Axes: the value axis line and the baseline, ticks and labels, the category labels.
  // Axis lines, cut at each break: the value break on the value axis, a category break between two categories.
  const ruled = (a: Pt, b: Pt, cuts: number[], horizontal: boolean): Mark[] => {
    const at = (p: Pt) => (horizontal ? p.x : p.y);
    const ends = [at(a), ...cuts.flatMap((c) => [c - breakGap / 2, c + breakGap / 2]), at(b)].sort((u, v) => u - v);
    const pt = (v: number) => (horizontal ? { x: v, y: a.y } : { x: a.x, y: v });
    const parts = ends.flatMap((v, i) => (i % 2 ? [] : [{ kind: "line", role: "axis", seg: [pt(v), pt(ends[i + 1]!)], stroke: AXIS_STROKE } as Mark]));
    return [...parts, ...cuts.flatMap((c) => breakMarks(horizontal ? c : a.x, horizontal ? a.y : c, breakGap, horizontal))];
  };
  const base = y.min <= 0 && y.max >= 0 && !y.log ? y.map(0) : bottom(plot);
  const catCuts = (state.categoryBreaks ?? []).flatMap((l) => {
    const ci = cols.findIndex((c) => c.label === l);
    return ci > 0 ? [(x[ci - 1]! + x[ci]!) / 2] : [];
  });
  marks.push(...ruled({ x: plot.left, y: base }, { x: right(plot), y: base }, catCuts, true));
  const catSpecs = xAxis.specs(plot);
  const avoid = catSpecs.flatMap((s) => s.candidates.map((c) => c.box));
  const axisX = ySide === "left" ? plot.left : right(plot);
  if (showAxis) {
    const cut = y.cut ? [y.mapT(y.cut.from + y.cut.gap / 2)] : [];
    marks.push(...ruled({ x: axisX, y: plot.top }, { x: axisX, y: bottom(plot) }, cut, false));
    marks.push(...yAxis.marks(plot, avoid));
  }
  if (y2) {
    marks.push({ kind: "line", role: "axis", seg: [{ x: right(plot), y: plot.top }, { x: right(plot), y: bottom(plot) }], stroke: AXIS_STROKE });
    marks.push(...y2Axis.marks(plot, avoid));
  }
  if (title) {
    const left = ySide === "left" ? frame.left : W - title.width;
    marks.push(textMark(title, { x: left, y: plot.top - titleDrop(plot) - pad - title.height }, 0, 0, { color: COLORS.ink, align: ySide === "left" ? "left" : "right" }, "axis-title", "axis-title"));
  }
  if (area) marks.push(...intervals);

  // Legend.
  const legendSlot = slotOf(legendGuide);
  if (legendPos === "top" || legendPos === "bottom" || legendPos === "right") {
    const entries =
      legendPos === "right"
        ? colLegend.marks({ x: legendSlot.left + gap, y: plot.top })
        : flowLegend.marks({ x: frame.left, y: legendSlot.top + (legendPos === "top" ? 0 : gap) });
    const fitted = fitEntries(entries, frame, "no room for the legend");
    marks.push(...fitted.marks);
    dropped.push(...fitted.dropped);
  }

  // Labels: CAGR pills (fixed), series names, point labels, the value line's label.
  const specs: LabelSpec[] = [];
  for (const a of arrowsWith(plot, (si, v) => yOf(plot, si, v))) {
    // Under a fixed axis top an arrow may land in the clipped stack.
    const pill = a.marks.find((m) => m.kind === "rect");
    const onArea = pill?.kind === "rect" && drawn.some((m) => m.role === "area" && shapesOf(m).some((sh) => shapeMeetsRect(sh, pill.rect)));
    if (a.top < frame.top || onArea) {
      dropped.push({ text: a.labels[0]!.text, box: a.labels[0]!.fixed!.box, reason: "no room for the CAGR arrow under a fixed axis top" });
      continue;
    }
    marks.push(...a.marks);
    specs.push(...a.labels);
  }
  const extra = layers.layout({
    plot, primary: y, secondary: y2, centre: i => x[i]!,
    anchor(category, name) {
      const ci = cols.findIndex(c => c.label === category);
      const si = series.findIndex(s => s.name === name);
      if (ci < 0 || si < 0 || raw(si, ci) == null) return;
      if (stack.includes(si)) return { x: x[ci]!, y: edgeY(si, ci, "top") };
      return trace.anchor(si, ci);
    },
  }, docked.slots);
  marks.push(...extra.marks);
  specs.push(...extra.labels);
  const nameSlot = slotOf(nameGuide);
  if (named.length) {
    const anchor = (si: number) => {
      if (!isLine(series[si])) return (edgeY(si, n - 1, "top") + edgeY(si, n - 1, "bot")) / 2;
      const last = trace.points.get(si)!.findLast((p) => p !== null);
      return last?.y ?? null;
    };
    const rows = named.flatMap((si) => {
      const ay = anchor(si);
      return ay === null ? [] : [{ si, y: ay, h: names.get(si)!.height }];
    });
    spread(rows, pad, frame.top, bottom(frame), clearance(fs).y);
    const x0 = nameSlot.left + gap;
    for (const r of rows) {
      const m = names.get(r.si)!;
      const cell = (id: string, role: string, t: Measured, left: number): LabelSpec => ({ id, text: t.lines.join(" "), key: id, role, color: COLORS.ink, candidates: [{ box: rectAt(left, r.y - t.height / 2, t.width, t.height), text: t, align: "left", cost: 0 }] });
      specs.push(cell("name:" + r.si, "series-label", m, x0 + valCol + rateCol));
      const rt = rates.get(r.si);
      if (rt !== undefined) specs.push(cell("cagr:" + r.si, "series-cagr", measure(fmtSignedPct(rt), { size: nameRows.size }), x0 + valCol));
      const last = lastLabel.get(r.si);
      if (last) specs.push(cell(r.si + ":" + last.ci, "point-label", measure(last.text, { size: nameRows.size }), x0));
    }
  }
  // Area labels: a value inside its band where it fits; the top band's above the stack when totals are off. A value
  // that fits nowhere is not asked for. Totals stand above the stack. Outside labels stay within SPACE.reach.
  // f at px, straight between categories.
  const along = (f: (ci: number) => number, px: number) => {
    const i = Math.max(0, Math.min(n - 2, x.findLastIndex((v) => v <= px)));
    const t = n > 1 ? Math.max(0, Math.min(1, (px - x[i]!) / (x[i + 1]! - x[i]! || 1))) : 0;
    return f(i) + (f(Math.min(n - 1, i + 1)) - f(i)) * t;
  };
  // The band's clear height over [l, r]: its edges are straight between categories, so their extremes are at the
  // ends and the categories between. None where the plot clips the stack: what is drawn there is not the data.
  const roomOver = (si: number, l: number, r: number): Band => {
    const at = [l, r, ...x.filter((v) => v > l && v < r)];
    if (at.some((px) => along((ci) => y.map(bands[ci]![stack.at(-1)!]!.top), px) < plot.top - EPS)) return { top: 0, bot: 0 };
    const edge = (k: keyof Band) => at.map((px) => along((ci) => edgeY(si, ci, k), px));
    return { top: Math.max(...edge("top")), bot: Math.min(...edge("bot")) };
  };
  const fits = (si: number, b: Rect) => { const e = roomOver(si, b.left, right(b)); return e.top <= b.top + EPS && e.bot >= bottom(b) - EPS; };
  const clampX = (w: number, px: number) => Math.max(plot.left + pad + w / 2, Math.min(right(plot) - pad - w / 2, px));
  const reach = em(fs, SPACE.reach);
  // Labels above the stack stay over the plot's width, a pad off the axes.
  const over = rectAt(plot.left + pad, frame.top, plot.width - 2 * pad, H);
  const aboveStack = (ci: number, shapes: (Measured & { rank: number })[], dirs: Pt[], from?: Pt, most?: number) =>
    around(topAt(ci), shapes, over, fs, dirs, from, most).filter((c) => contains(over, c.box));
  const UPWARD: Pt[] = [{ x: 0, y: -1 }, { x: -Math.SQRT1_2, y: -Math.SQRT1_2 }, { x: Math.SQRT1_2, y: -Math.SQRT1_2 }, { x: -1, y: 0 }, { x: 1, y: 0 }];
  const topAt = (ci: number): Disc => ({ x: x[ci]!, y: stack.length ? edgeY(stack.at(-1)!, ci, "top") : base, r: 0 });
  // A value over a fixed axis top is not drawn as its value: it is not labelled.
  const overTop = (v: number, text: string, px: number) =>
    v - y.max > EPS * Math.max(1, Math.abs(y.max)) && !!dropped.push({ text, box: rectAt(px, plot.top, 0, 0), reason: "over the fixed axis top" });
  const segMode = state.segmentLabels ?? "none";
  for (const si of stack) {
    const s = series[si]!;
    const mode = segMode !== "none" ? "all" : s.labels;
    const color = isDark(s.color) ? COLORS.onDark : COLORS.ink;
    const outside = si === stack.at(-1) && !(state.showTotals && !is100);
    for (const ci of labelled(mode, cols.map((c) => c.values[si]))) {
      const v = raw(si, ci) ?? 0;
      if (v <= 0) continue;
      const o = overrideFor(state.labels, s.name, cols[ci]!.label);
      const share = pct(plotted(si, ci) * (is100 ? 1 : 1 / denom(ci)));
      const val = formatted(v, unit, o);
      const shown = is100 ? (segMode === "value" ? val : segMode === "both" ? val + " (" + share + ")" : share) : segMode === "percent" ? share : segMode === "both" ? val + " (" + share + ")" : val;
      const text = o?.text ?? shown;
      const anchor = { x: x[ci]!, y: (edgeY(si, ci, "top") + edgeY(si, ci, "bot")) / 2 };
      if (overTop(bands[ci]![si]!.top, text, anchor.x)) continue;
      // Inside: anywhere along the category's own stretch of the band, centred in the band's clear height there.
      const cell = [ci > 0 ? (x[ci - 1]! + x[ci]!) / 2 : plot.left, ci < n - 1 ? (x[ci]! + x[ci + 1]!) / 2 : right(plot)] as const;
      const shapes = labelShapes(text, { size: fs });
      const insides = shapes.flatMap((m) => {
        const out: Candidate[] = [];
        for (let px = clampX(m.width, cell[0]); px <= clampX(m.width, cell[1]) + EPS; px += gap) {
          const e = roomOver(si, px - m.width / 2, px + m.width / 2);
          if (e.bot - e.top < m.height) continue;
          // Centred in the clear height, else nearer either edge when the band is tall.
          const slack = (e.bot - e.top - m.height) / 2;
          for (const dy of slack > m.height ? [0, -slack / 2, slack / 2] : [0]) {
            const c = centred({ x: px, y: (e.top + e.bot) / 2 + dy }, m, em(fs, m.rank * LABEL_COST.shape) + Math.hypot(px - anchor.x, dy));
            out.push({ ...c, color });
          }
        }
        return out;
      });
      const candidates = [...insides, ...(outside ? aboveStack(ci, shapes, UPWARD, anchor, reach) : [])];
      if (!candidates.length && !o) continue;
      const spec = overridden({ id: si + ":" + ci, text, key: "area:" + si, role: "segment-label", color: COLORS.ink, candidates }, o, anchor, (b) => (fits(si, b) ? color : COLORS.ink));
      if (spec) specs.push(spec);
    }
  }
  if (area && !is100 && state.showTotals)
    cols.forEach((_c, ci) => {
      const text = formatted(totals[ci]!, unit);
      if (overTop(totals[ci]!, text, x[ci]!)) return;
      const candidates = aboveStack(ci, labelShapes(text, { size: fs }), UPWARD, undefined, reach);
      specs.push({ id: "total:" + ci, text, key: "total:" + ci, role: "total", priority: 1, color: COLORS.ink, candidates });
    });
  specs.push(...lineLabelSpecs({
    state, lines, fs, bounds: frame,
    point: (si, ci) => trace.points.get(si)![ci] ?? null,
    unitOf: (si) => (onSec(si) && y2 ? unit2 : unit),
    skip: (si, ci) => lastLabel.get(si)?.ci === ci,
  }));

  const placed = place([...catSpecs, ...specs], [...marks.flatMap((m) => (m.kind === "native" ? m.drawn : [m]))], frame, fs);
  marks.push(...labelMarks(placed));
  return { width: W, height: H, marks: breakUnder(marks, placed), dropped: [...dropped, ...extra.dropped, ...placed.dropped] };
}

/** The numeric x range a native XY chart pins so its points land on the scene's positions. */
function xRange(v: number[], plot: Rect, x: number[]) {
  const k = (v.at(-1)! - v[0]!) / (x.at(-1)! - x[0]! || 1);
  return { min: v[0]! - (x[0]! - plot.left) * k, max: v.at(-1)! + (right(plot) - x.at(-1)!) * k };
}

/** A series' compound growth between two categories (per year where `cagrSpan` finds years), or null when it cannot be had. */
export function growth(cols: { label: string; values: (number | null)[] }[], si: number | null, spec: CagrArrowSpec, total?: (ci: number) => number): { rate: number; annual: boolean } | null {
  const a = cols.findIndex((c) => c.label === spec.from);
  const b = cols.findIndex((c) => c.label === spec.to);
  if (a < 0 || b < 0 || a === b) return null;
  const v = (ci: number) => (total ? total(ci) : (cols[ci]!.values[si!] ?? 0));
  return cagrOf(v(a), v(b), spec, Math.abs(b - a));
}

/** A series' compound growth rate between two categories, or null when it cannot be had. */
export const rate = (...args: Parameters<typeof growth>): number | null => growth(...args)?.rate ?? null;

/**
 * A CAGR arrow over a line or an area's top: from one category's point to another's, lifted just clear
 * of every point between, its rate in a pill at the middle and its caption above.
 */
function cagrArrows(
  state: StackedColumnState,
  cols: StackedColumnState["columns"],
  x: number[],
  top: ((ci: number) => number) | null,
  lines: number[],
  yOf: (si: number, v: number) => number,
  fs: number,
): { marks: Mark[]; labels: LabelSpec[]; top: number }[] {
  const pad = em(fs, SPACE.pad);
  return state.cagrArrows.flatMap((spec, i) => {
    const si = top ? null : (lines.find((l) => state.series[l]!.name === spec.series) ?? lines[0] ?? null);
    const r = top ? growth(cols, null, spec, (ci) => cols[ci]!.values.reduce<number>((s, v, k) => s + (isLine(state.series[k]) ? 0 : Math.max(0, v ?? 0)), 0)) : si === null ? null : growth(cols, si, spec);
    if (r === null) return [];
    const [a, b] = [cols.findIndex((c) => c.label === spec.from), cols.findIndex((c) => c.label === spec.to)];
    const yAt = (ci: number) => (top ? top(ci) : yOf(si!, cols[ci]!.values[si!] ?? 0));
    const key = "arrow:" + i;
    const text = cagrText(r);
    const m = measure(text, { size: fs });
    const pill = { w: m.width + 2 * em(fs, SPACE.gap), h: m.height + 2 * pad };
    const [pa, pb] = [{ x: x[a]!, y: yAt(a) }, { x: x[b]!, y: yAt(b) }];
    const chord = (px: number) => pa.y + ((pb.y - pa.y) * (px - pa.x)) / (pb.x - pa.x || 1);
    const [lo, hi] = a < b ? [a, b] : [b, a];
    const clear = Math.max(0, ...x.slice(lo, hi + 1).map((px, k) => chord(px) - yAt(lo + k)));
    const lift = pad + pill.h / 2 + clear;
    const seg: [Pt, Pt] = [{ x: pa.x, y: pa.y - lift }, { x: pb.x, y: pb.y - lift }];
    const mid = { x: (seg[0].x + seg[1].x) / 2, y: (seg[0].y + seg[1].y) / 2 };
    const rect = rectAt(mid.x - pill.w / 2, mid.y - pill.h / 2, pill.w, pill.h);
    const marks: Mark[] = [
      { kind: "line", role: "cagr-arrow", key, obstacle: "hard", seg, stroke: { color: COLORS.ink, weight: STROKE.trend, arrow: true } },
      { kind: "rect", role: "cagr-pill", key, rect, fill: COLORS.onDark, stroke: { color: COLORS.ink, weight: STROKE.axis }, preset: "RoundRectangle", adjustments: [0.5] },
    ];
    const fixed = (id: string, t: string, mm: Measured, box: Rect): LabelSpec => ({ id, text: t, key, color: COLORS.ink, candidates: [], fixed: { box, text: mm, align: "center", cost: 0, onOwn: true } });
    const labels = [fixed(key, text, m, rectAt(mid.x - m.width / 2, mid.y - m.height / 2, m.width, m.height))];
    let reach = Math.min(rect.top, ...seg.map((p) => p.y));
    if (spec.caption) {
      const c = measure(spec.caption, { size: fs });
      const box = rectAt(mid.x - c.width / 2, rect.top - c.height, c.width, c.height);
      labels.push(fixed(key + ":caption", spec.caption, c, box));
      reach = Math.min(reach, box.top);
    }
    return [{ marks, labels, top: reach }];
  });
}
