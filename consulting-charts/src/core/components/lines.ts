import { isDark } from "../chart/theme.ts";
import {
  type Candidate, type Disc, type Domain, type Dropped, type Guide, type LabelSpec, type Mark, type Measured, type Pt,
  type Rect, type Scale, type Scene, AXIS_STROKE, COLORS, OFFICE, SPACE, STROKE, around, bottom, breakMarks, broken,
  categoryAxis, clearance, slotsOf, centred, dock, EPS, MAX_ROUNDS, em, fitEntries, fitTicks, axis, breakUnder, labelMarks,
  LABEL_COST, MAX_LABEL_LINES, fit, labelShapes, legend, lineHeight, linear, log, measure, place, rectAt, right,
  scale, sizesFor, spread, textMark,
  contains, shapeMeetsRect, shapesOf,
} from "../chart/index.ts";
import { type CagrArrowSpec, type StackedColumnState, layoutOf, orderedColumns } from "./column-state.ts";
import type { LabelOverride } from "./labels.ts";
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
import type { ErrorBarSpec, PointLabels, SeriesSpec, UnitFormat } from "./column-state.ts";

export const isLine = (s: SeriesSpec | undefined) => s?.type === "line";
export const isNet = (s: SeriesSpec | undefined) => s?.type === "net";
export const isTable = (s: SeriesSpec | undefined) => s?.type === "table";

const NATIVE_MARKER = { none: "None", circle: "Circle", square: "Square", diamond: "Diamond", triangle: "Triangle" } as const;
export const nativeMarker = (s: SeriesSpec) => NATIVE_MARKER[s.marker ?? "none"];

/** Fills each interior null with the point on the straight line between its known neighbours. */
export function bridgeGaps(pts: (Pt | null)[]): (Pt | null)[] {
  return pts.map((p, i) => {
    if (p) return p;
    const a = pts.slice(0, i).findLastIndex((q) => q !== null);
    const b = pts.findIndex((q, j) => j > i && q !== null);
    if (a < 0 || b < 0) return null;
    const [pa, pb] = [pts[a]!, pts[b]!];
    const t = (i - a) / (b - a);
    return { x: pa.x + (pb.x - pa.x) * t, y: pa.y + (pb.y - pa.y) * t };
  });
}

/** A line-only chart's categories as ascending numbers, or null when any is not one. */
export function numericCategories(o: { bar: boolean; order: number[]; columns: { label: string }[] }): number[] | null {
  if (o.bar || o.order.length > 0 || o.columns.length < 2) return null;
  const xs = o.columns.map((c) => (/^\s*-?\d+(\.\d+)?\s*$/.test(c.label) ? Number(c.label) : NaN));
  return xs.every((x, i) => Number.isFinite(x) && (i === 0 || x > xs[i - 1]!)) ? xs : null;
}

/** The runs of consecutive points a polyline draws through. */
const runs = (pts: (Pt | null)[]): Pt[][] =>
  pts.reduce<Pt[][]>((out, p, i) => {
    if (!p) return out;
    if (i === 0 || !pts[i - 1]) out.push([]);
    out[out.length - 1]!.push(p);
    return out;
  }, []);

/** A series' drawn marks: its line (soft) and markers (hard), keyed so its own labels may touch them. */
export function seriesMarks(s: SeriesSpec, si: number, pts: (Pt | null)[], drawLine: boolean): Mark[] {
  const stroke = { color: s.color, weight: STROKE.series, ...(s.lineStyle === "dash" ? { dash: "dash" as const } : {}) };
  const line: Mark[] =
    drawLine && s.lineStyle !== "none"
      ? runs(pts).filter((r) => r.length > 1).map((points) => ({ kind: "path", role: "series-line", key: "line:" + si, points, stroke }))
      : [];
  const shape = s.marker && s.marker !== "none" ? s.marker : null;
  const markers: Mark[] = shape
    ? pts.flatMap((at, ci) => (at ? [{ kind: "marker", role: "marker", key: si + ":" + ci, at, shape, size: OFFICE.lineMarkerSize, color: s.color } as Mark] : []))
    : [];
  return [...line, ...markers];
}

/** Error bars between two series at every category; a thin bar gets caps, a thick one is a football field bar. */
export function errorBarMarks(series: SeriesSpec[], bars: ErrorBarSpec[], point: (si: number, ci: number) => Pt | null, n: number, across: boolean): Mark[] {
  const index = (name: string) => series.findIndex((s) => s.name === name);
  const cap = OFFICE.markerSize / 2;
  return bars.flatMap((spec) => {
    const [a, b] = [index(spec.from), index(spec.to)];
    if (a < 0 || b < 0 || a === b) return [];
    const stroke = { color: spec.color ?? COLORS.ink, weight: spec.weight ?? STROKE.axis };
    return Array.from({ length: n }, (_x, ci) => [point(a, ci), point(b, ci)] as const).flatMap(([p, q]): Mark[] => {
      if (!p || !q) return [];
      const bar: Mark = { kind: "line", role: "error-bar", seg: [p, q], stroke };
      // A thick one is a floating bar: drawn as a rect, so labels keep off all of it.
      const w = stroke.weight;
      if (w >= cap)
        return [{ kind: "rect", role: "error-bar", fill: stroke.color, rect: across
          ? rectAt(Math.min(p.x, q.x), p.y - w / 2, Math.abs(q.x - p.x), w)
          : rectAt(p.x - w / 2, Math.min(p.y, q.y), w, Math.abs(q.y - p.y)) }];
      const caps = [p, q].map((e): Mark => ({
        kind: "line",
        role: "error-bar",
        seg: across ? [{ x: e.x, y: e.y - cap }, { x: e.x, y: e.y + cap }] : [{ x: e.x - cap, y: e.y }, { x: e.x + cap, y: e.y }],
        stroke: { ...stroke, weight: Math.max(stroke.weight, STROKE.axis) },
      }));
      return [bar, ...caps];
    });
  });
}

/** Series a thin error bar spans stay unnamed and unlabelled. */
export const spanned = (series: SeriesSpec[], bars: ErrorBarSpec[]) =>
  new Set(bars.filter((b) => (b.weight ?? STROKE.axis) < OFFICE.markerSize / 2).flatMap((b) => [b.from, b.to]).map((n) => series.findIndex((s) => s.name === n)));

/** Which categories a series labels. */
export function labelled(mode: PointLabels | undefined, values: (number | null | undefined)[]): number[] {
  const at = values.flatMap((v, ci) => (v == null ? [] : [ci]));
  return mode === "all" ? at : mode === "last" ? at.slice(-1) : [];
}

/** Above, below, right, left: a line's value label prefers to sit over its point. */
const LINE_DIRS: Pt[] = [{ x: 0, y: -1 }, { x: 0, y: 1 }, { x: 1, y: 0 }, { x: -1, y: 0 }];

/** A point label on a line: beside its marker, else wherever the point solver finds room; the lines are soft obstacles. */
function pointSpec(id: string, text: string, at: Pt, s: SeriesSpec, fs: number, bounds: Rect, color = COLORS.ink, first?: Pt, end = 0): LabelSpec {
  const r = s.marker && s.marker !== "none" ? OFFICE.lineMarkerSize / 2 : STROKE.series / 2;
  const disc: Disc = { ...at, r };
  const shapes = labelShapes(text, { size: fs });
  // A thick bar's end is labelled only outward, in the bar's own row; a thin one's anywhere around, outward first.
  const dirs = first && end ? [first] : first ? [first, ...LINE_DIRS.filter((d) => d.x !== first.x || d.y !== first.y)] : LINE_DIRS;
  const candidates = dirs
    .flatMap((d) => around(disc, shapes, bounds, fs, [d]))
    .filter((c) => !c.leader && contains(bounds, c.box));
  return { id, text, key: id, role: "point-label", color, candidates, ...(end ? {} : { point: { at: disc, text: shapes[0]!, within: bounds } }) };
}

/** A label override applied to a spec: hidden drops it, a moved one is fixed at its offset (with a leader if asked). */
function overridden(spec: LabelSpec, o: LabelOverride | undefined, anchor: Pt, recolor?: (box: Rect) => string | undefined): LabelSpec | null {
  if (!o) return spec;
  if (o.hidden) return null;
  const home = spec.candidates[0];
  if (!home || (!o.dx && !o.dy)) return spec;
  const box = { ...home.box, left: home.box.left + (o.dx ?? 0), top: home.box.top + (o.dy ?? 0) };
  const c = { x: box.left + box.width / 2, y: box.top + box.height / 2 };
  const leader = o.leader ? ([anchor, { x: c.x, y: Math.abs(c.y - anchor.y) > box.height / 2 ? (c.y > anchor.y ? box.top : bottom(box)) : c.y }] as [Pt, Pt]) : undefined;
  const color = recolor?.(box);
  return { ...spec, fixed: { ...home, box, onOwn: true, ...(leader ? { leader } : {}), ...(color ? { color } : {}) } };
}

/** The lines' point labels, as each series asks, with the chart's label overrides applied. */
export function lineLabelSpecs(o: {
  state: StackedColumnState;
  lines: number[];
  point: (si: number, ci: number) => Pt | null;
  unitOf: (si: number) => UnitFormat;
  fs: number;
  bounds: Rect;
  skip?: (si: number, ci: number) => boolean;
}): LabelSpec[] {
  const { state } = o;
  const cols = orderedColumns(state);
  const spanSkip = spanned(state.series, state.errorBars ?? []);
  // An error bar's end is labelled outward, away from its other end.
  const index = (name: string) => state.series.findIndex((s) => s.name === name);
  const partner = new Map((state.errorBars ?? []).flatMap((e) => [[index(e.from), index(e.to)], [index(e.to), index(e.from)]] as const));
  // A thick bar's end is as wide as the bar: its labels keep half a bar's weight off the point.
  const half = new Map((state.errorBars ?? []).flatMap((e) => {
    const w = e.weight ?? STROKE.axis;
    return w >= OFFICE.markerSize / 2 ? [[index(e.from), w / 2], [index(e.to), w / 2]] as const : [];
  }));
  const outward = (si: number, ci: number, at: Pt): Pt | undefined => {
    const p = partner.has(si) ? o.point(partner.get(si)!, ci) : null;
    if (!p) return undefined;
    const [dx, dy] = [at.x - p.x, at.y - p.y];
    return Math.abs(dx) > Math.abs(dy) ? { x: Math.sign(dx) || 1, y: 0 } : { x: 0, y: Math.sign(dy) || -1 };
  };
  // A label needs a mark: a marker, a line through the point, or an error bar ending there.
  const drawn = (s: SeriesSpec, si: number, ci: number) =>
    (s.marker !== undefined && s.marker !== "none") ||
    (s.lineStyle !== "none" && (!!o.point(si, ci - 1) || !!o.point(si, ci + 1))) ||
    (partner.has(si) && cols[ci]!.values[partner.get(si)!] != null);
  return o.lines.flatMap((si) => {
    const s = state.series[si]!;
    if (spanSkip.has(si)) return [];
    return labelled(s.labels, cols.map((c) => c.values[si])).flatMap((ci) => {
      const at = o.point(si, ci);
      if (!at || o.skip?.(si, ci) || !drawn(s, si, ci)) return [];
      const ov = overrideFor(state.labels, s.name, cols[ci]!.label);
      const spec = overridden(pointSpec(si + ":" + ci, formatted(cols[ci]!.values[si]!, o.unitOf(si), ov), at, s, o.fs, o.bounds, COLORS.ink, outward(si, ci, at), half.get(si)), ov, at);
      return spec ? [spec] : [];
    });
  });
}

const overrideFor = (labels: LabelOverride[] | undefined, series: string, category: string) =>
  labels?.find((o) => (o.on ?? "value") === "value" && o.series === series && o.category === category);

const formatted = (v: number, unit: UnitFormat, o?: LabelOverride) =>
  o?.text ?? fmtVal(v, o?.prefix ?? unit.prefix ?? "", o?.suffix ?? unit.suffix ?? "", o?.decimals ?? unit.decimals);


/** A line or area chart: no columns, upright. The column chart draws the rest. */
/** A line or area chart's legend: as asked, else series names when there is more than one series. */
export const lineLegend = (s: StackedColumnState) => s.legendPosition ?? (s.series.length < 2 ? "none" : "series");

export const isLineChart = (s: StackedColumnState) =>
  Boolean(s.area) || (s.orientation !== "bar" && s.series.length > 0 && s.series.every(isLine));

type Band = { top: number; bot: number };

/** A line or area chart as a scene: native series on a pinned plot, kernel axes, labels placed in one call. */
export function lineScene(state: StackedColumnState): Scene {
  const fs = fontSizeOf(state);
  const [W, H] = [state.widthPt, state.heightPt];
  const frame = rectAt(0, 0, W, H);
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const sideMax = (W * (1 - SPACE.plotShare)) / 2;
  const area = Boolean(state.area);
  const cols = orderedColumns(state);
  const n = cols.length;
  const series = state.series;
  const areaIdx = area ? series.flatMap((s, i) => (isLine(s) || isNet(s) || isTable(s) ? [] : [i])) : [];
  // Only areas take shares: lines alone keep their values.
  const is100 = areaIdx.length > 0 && layoutOf(state) === "100%";
  // Bottom of the stack first: the first row goes on top unless the order is reversed.
  const stack = state.segmentOrder === "reverse" ? areaIdx : [...areaIdx].reverse();
  const lines = series.flatMap((s, i) => (isLine(s) ? [i] : []));
  const onSec = (si: number) => is100 || (series[si]!.axis === "secondary" && state.secondaryAxis !== false);
  const secLines = lines.filter(onSec);
  const priLines = lines.filter((si) => !onSec(si));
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
  const unit2 = { ...state.secondaryUnit, decimals: state.secondaryUnit?.decimals ?? dataDecimals(secLines.flatMap((si) => cols.map((c) => c.values[si]))) };
  const pct = (v: number, decimals = 0) => fmtVal(v * 100, "", "%", decimals);
  const tickFmt = (u: UnitFormat, percent: boolean) => (v: number, s: Scale) =>
    percent ? pct(v, Math.max(0, s.decimals - 2)) : fmtVal(v, u.prefix ?? "", u.suffix ?? "", s.decimals);

  // A value break cuts the axis of a line chart; an area stacks natively, so it cannot be cut.
  const brk = !area && !state.logScale && state.valueBreak ? state.valueBreak : null;
  const breakGap = em(fs, SPACE.breakGap);
  // Domains: the most ticks whose labels keep a line of space between them.
  const space = em(fs, SPACE.tickSpace);
  const values = (idx: number[]) => idx.flatMap((si) => cols.flatMap((c) => (c.values[si] == null ? [] : [c.values[si]!])));
  const domainFor = (plot: Rect, primary: boolean): Domain => {
    const len = plot.height;
    const vs = primary ? [...(area ? totals : []), ...values(priLines)] : values(secLines);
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
      const y2 = secLines.length || (is100 && lines.length) ? scale(domainFor(plot, false), r0, r1) : null;
      cache = { key, y: scale(domainFor(plot, true), r0, r1), y2 };
    }
    return cache;
  };
  const yOf = (plot: Rect, si: number, v: number) => {
    const s = scales(plot);
    return (isLine(series[si]) && onSec(si) && s.y2 ? s.y2 : s.y).map(v);
  };

  // Categories: an area runs edge to edge, lines sit mid-slot; numbers (years) are spaced by value.
  const numeric = area ? null : numericCategories({ bar: false, order: [], columns: cols });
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
  const guides: Guide[] = [
    xAxis.guide,
    ...(showAxis ? [yAxis.guide] : []),
    ...(hasSec ? [y2Axis.guide] : []),
    nameGuide,
    { side: "top", size: (p) => titleDrop(p) + (title ? title.height + pad : 0) },
    legendGuide,
  ];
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
  const pointOf = (si: number, ci: number) => (raw(si, ci) == null ? null : { x: x[ci]!, y: yOf(plot, si, raw(si, ci)!) });
  // As PowerPoint draws them: the plot clips a stack over a fixed axis top.
  const edgeY = (si: number, ci: number, which: keyof Band) => Math.max(plot.top, Math.min(bottom(plot), y.map(bands[ci]![si]![which])));
  const linePts = lines.map((si) => (state.interpolate ? bridgeGaps : (p: (Pt | null)[]) => p)(cols.map((_c, ci) => pointOf(si, ci))));
  const drawn: Mark[] = [
    ...stack.map((si): Mark => {
      const edge = (k: keyof Band) => x.map((px, ci) => ({ x: px, y: edgeY(si, ci, k) }));
      return { kind: "path", role: "area", key: "area:" + si, obstacle: "hard", fill: series[si]!.color, points: [...edge("top"), ...edge("bot").reverse()] };
    }),
    ...lines.flatMap((si, k) => seriesMarks(series[si]!, si, linePts[k]!, true)),
  ];
  // The native chart plots a cut axis's values in its unbroken (t) space; a log axis is native.
  const plotT = (v: number) => (y.log ? v : y.t(v));
  const nativeSeries: NativeLineSeries[] = [
    ...stack.map((si) => ({ name: series[si]!.name, values: cols.map((_c, ci) => plotted(si, ci)), color: series[si]!.color, area: true })),
    ...lines.map((si) => {
      const [s, sec] = [series[si]!, onSec(si) && !!y2];
      const values = cols.map((c) => (c.values[si] == null ? null : sec ? c.values[si]! : plotT(c.values[si]!)));
      const look = { marker: nativeMarker(s), markerSize: OFFICE.lineMarkerSize, dash: s.lineStyle === "dash", smooth: s.smooth };
      return { name: s.name, values, color: s.color, secondary: sec, weight: s.lineStyle === "none" ? 0 : STROKE.series, ...look };
    }),
  ];
  const ends = (s: Scale): [number, number] => [s.log ? s.min : s.t(s.min), s.log ? s.max : s.t(s.max)];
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
  marks.push(...errorBarMarks(series, state.errorBars ?? [], (si, ci) => pointOf(si, ci), n, false));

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
  if (state.valueLine && state.valueLine.value >= y.min && state.valueLine.value <= y.max) {
    const vl = state.valueLine;
    const at = y.map(vl.value);
    marks.push({ kind: "line", role: "value-line", key: "value-line", breaks: true, seg: [{ x: plot.left, y: at }, { x: right(plot), y: at }], stroke: { color: vl.color ?? COLORS.ink, weight: STROKE.axis, dash: "dash" } });
    if (vl.label) {
      const m = measure(vl.label, { size: fs });
      const box = (top: number): Candidate => ({ box: rectAt(right(plot) - m.width, top, m.width, m.height), text: m, align: "right", cost: 0 });
      specs.push({ id: "value-line", text: vl.label, key: "value-line", color: vl.color ?? COLORS.ink, candidates: [box(at - pad - m.height), { ...box(at + pad), cost: pad }] });
    }
  }
  const nameSlot = slotOf(nameGuide);
  if (named.length) {
    const anchor = (si: number) => {
      if (!isLine(series[si])) return (edgeY(si, n - 1, "top") + edgeY(si, n - 1, "bot")) / 2;
      const last = linePts[lines.indexOf(si)]!.findLast((p) => p !== null);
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
    point: (si, ci) => linePts[lines.indexOf(si)]![ci] ?? null,
    unitOf: (si) => (onSec(si) && y2 ? unit2 : unit),
    skip: (si, ci) => lastLabel.get(si)?.ci === ci,
  }));

  const placed = place([...catSpecs, ...specs], [...marks.flatMap((m) => (m.kind === "native" ? m.drawn : [m]))], frame, fs);
  marks.push(...labelMarks(placed));
  return { width: W, height: H, marks: breakUnder(marks, placed), dropped: [...dropped, ...placed.dropped] };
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
