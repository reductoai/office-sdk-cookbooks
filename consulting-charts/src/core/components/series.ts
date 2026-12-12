// Lines, point series and intervals share projections in combination and standalone charts.
import {
  type Disc, type LabelSpec, type Mark, type Pt, type Rect, type Scale, COLORS, OFFICE, STROKE,
  around, bottom, contains, labelShapes, rectAt,
} from "../chart/index.ts";
import type { NativeLineSeries } from "../chart/native.ts";
import { orderedColumns, type StackedColumnState } from "./column-state.ts";
import type { LabelOverride } from "./labels.ts";
import { fmtVal } from "./shared.ts";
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

/** A dumbbell link, capped error bar or thick football-field interval between two named series. */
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
      if (spec.caps === false) return [bar];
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
  new Set(bars.filter((b) => b.caps !== false && (b.weight ?? STROKE.axis) < OFFICE.markerSize / 2).flatMap((b) => [b.from, b.to]).map((n) => series.findIndex((s) => s.name === n)));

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
export function overridden(spec: LabelSpec, o: LabelOverride | undefined, anchor: Pt, recolor?: (box: Rect) => string | undefined): LabelSpec | null {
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

export const overrideFor = (labels: LabelOverride[] | undefined, series: string, category: string) =>
  labels?.find((o) => (o.on ?? "value") === "value" && o.series === series && o.category === category);

export const formatted = (v: number, unit: UnitFormat, o?: LabelOverride) =>
  o?.text ?? fmtVal(v, o?.prefix ?? unit.prefix ?? "", o?.suffix ?? unit.suffix ?? "", o?.decimals ?? unit.decimals);



type Projection = {
  primary: Scale;
  secondary: Scale | null;
  project: (category: number, position: number) => Pt;
  /** The primary axis coordinates expected by the native chart (a cut or a displaced baseline). */
  nativeValue: (value: number) => number;
};

/** Resolve axis ownership once, before docking. Project all geometry from the final scales. */
export function prepareSeries(state: StackedColumnState, cols: StackedColumnState["columns"], lines: number[], is100: boolean) {
  const onSec = (si: number) => is100 || (state.series[si]!.axis === "secondary" && state.secondaryAxis !== false);
  const primary: number[] = [], secondary: number[] = [];
  for (const si of lines) {
    const domain = onSec(si) ? secondary : primary;
    for (const c of cols) {
      const v = c.values[si];
      if (v != null) domain.push(v);
    }
  }
  function layout(p: Projection) {
    const point = (si: number, ci: number) => {
      const v = cols[ci]?.values[si];
      const axis = onSec(si) && p.secondary ? p.secondary : p.primary;
      return v == null ? null : p.project(ci, axis.map(v));
    };
    const points = new Map<number, (Pt | null)[]>();
    const marks: Mark[] = [];
    const native: NativeLineSeries[] = [];
    for (const si of lines) {
      const series = state.series[si]!;
      const raw = cols.map((_c, ci) => point(si, ci));
      const pts = state.interpolate ? bridgeGaps(raw) : raw;
      points.set(si, pts);
      marks.push(...seriesMarks(series, si, pts, true));
      if (state.orientation === "bar") continue;
      const secondary = onSec(si) && !!p.secondary;
      native.push({
        name: series.name,
        values: cols.map(c => {
          const v = c.values[si];
          return v == null ? null : secondary ? v : p.nativeValue(v);
        }),
        color: series.color, secondary,
        weight: series.lineStyle === "none" ? 0 : STROKE.series,
        marker: nativeMarker(series), markerSize: OFFICE.lineMarkerSize, dash: series.lineStyle === "dash", smooth: series.smooth,
      });
    }
    const intervals = errorBarMarks(state.series, state.errorBars ?? [], point, cols.length, state.orientation === "bar");
    const anchor = (si: number, ci: number) => cols[ci]?.values[si] == null ? undefined : points.get(si)?.[ci] ?? undefined;
    return { points, marks, native, intervals, anchor };
  }
  return { onSec, primary, secondary, layout };
}
