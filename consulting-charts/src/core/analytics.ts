import * as z from "zod";
import {
  type Scene,
  type Rect,
  type Pt,
  COLORS,
  SPACE,
  STROKE,
  isDark,
  fit,
  line,
  textMark,
  measure,
  linear,
  scale,
  fitTicks,
  lineHeight,
  rectAt,
  right,
  bottom,
  centre,
  em,
} from "./chart/index.ts";
import { fontSizeOf, fmtVal, PALETTES } from "./components/shared.ts";

/** Geometry shared by analytical charts. All sizes are in slide points. */
const Size = z.strictObject({
  widthPt: z.number().positive(),
  heightPt: z.number().positive(),
  fontSize: z.number().positive().optional(),
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  decimals: z.number().int().min(0).max(10).optional(),
  colors: z.array(z.string()).min(1).optional(),
});
const Row = z.strictObject({
  label: z.string().trim().min(1),
  values: z.array(z.number()).min(1),
  color: z.string().optional(),
});
const Matrix = Size.extend({ columns: z.array(z.string().min(1)).min(1), rows: z.array(Row).min(1) });
export type Matrix = z.infer<typeof Matrix>;
const Item = z.strictObject({
  label: z.string().trim().min(1),
  value: z.number().nonnegative(),
  color: z.string().optional(),
});
export const HeatmapState = Matrix.extend({ domain: z.tuple([z.number(), z.number()]).optional() });
export type HeatmapState = z.infer<typeof HeatmapState>;
export const BumpState = Matrix.extend({ ascending: z.boolean().optional() });
export type BumpState = z.infer<typeof BumpState>;
export const SmallMultiplesState = Matrix.extend({
  across: z.number().int().positive().optional(),
  mark: z.enum(["line", "bar"]).optional(),
});
export type SmallMultiplesState = z.infer<typeof SmallMultiplesState>;
export const BoxPlotState = Size.extend({ rows: z.array(Row).min(1) });
export type BoxPlotState = z.infer<typeof BoxPlotState>;
export const FunnelState = Size.extend({ items: z.array(Item).min(1) });
export type FunnelState = z.infer<typeof FunnelState>;
export const TreemapState = Size.extend({ items: z.array(Item).min(1) });
export type TreemapState = z.infer<typeof TreemapState>;
type Sized = z.infer<typeof Size>;
type Cell = z.infer<typeof Item>;

function canvas(s: Sized) {
  const { widthPt: w, heightPt: h } = s,
    fs = fontSizeOf(s),
    pad = em(fs, SPACE.pad);
  const scene: Scene = { width: w, height: h, marks: [], dropped: [] };
  const marks = scene.marks;
  const colors = s.colors ?? PALETTES.emerald.series;
  const color = (i: number) => colors[i % colors.length]!;
  const fmt = (v: number) => fmtVal(v, s.unitPrefix, s.unitSuffix, s.decimals);
  function label(
    value: string,
    box: Rect,
    role: string,
    fill: string = COLORS.ink,
    bold = false,
    align: "center" | "left" | "right" = "center",
    key?: string,
  ) {
    const m = fit(value, { size: fs, bold }, box.width, 2, box.height);
    if (!m) {
      scene.dropped.push({ text: value, box, reason: "Label does not fit its cell" });
      return;
    }
    const a = align === "left" ? 0 : align === "right" ? 1 : 0.5;
    marks.push(
      textMark(m, { x: box.left + box.width * a, y: centre(box).y }, a, 0.5, { color: fill, bold, align }, role, key),
    );
  }
  const block = (rect: Rect, fill: string, role: string, key: string) =>
    marks.push({ kind: "rect", rect, fill, role, key, stroke: { color: COLORS.paper, weight: STROKE.axis } });
  const dot = (at: Pt, fill: string, key: string) =>
    marks.push({ kind: "disc", disc: { ...at, r: fs * SPACE.pad }, fill, role: "point", key });
  const gutter = (names: string[]) =>
    Math.min(w / 3, Math.max(...names.map((n) => measure(n, { size: fs }).width)) + 2 * pad);
  return { scene, marks, w, h, fs, pad, color, fmt, label, block, dot, gutter };
}
const ink = (fill: string) => (isDark(fill) ? COLORS.onDark : COLORS.ink);
const extent = (rows: Matrix["rows"]) => {
  let lo = Infinity,
    hi = -Infinity;
  for (const row of rows)
    for (const v of row.values) {
      lo = Math.min(lo, v);
      hi = Math.max(hi, v);
    }
  return [lo, hi] as const;
};

export function heatmapScene(s: HeatmapState) {
  const { scene, w, h, pad, fmt, label, block, gutter } = canvas(s);
  const [lo, hi] = s.domain ?? extent(s.rows);
  const colors = s.colors ?? [COLORS.shade, ...PALETTES.emerald.series.slice().reverse()];
  const left = gutter(s.rows.map((r) => r.label)),
    cw = (w - left) / s.columns.length,
    rh = h / (s.rows.length + 1);
  s.columns.forEach((v, i) => label(v, rectAt(left + i * cw, 0, cw, rh), "column", COLORS.ink, true));
  s.rows.forEach((r, i) => {
    const y = (i + 1) * rh;
    label(r.label, rectAt(0, y, left - pad, rh), "row", COLORS.ink, false, "left");
    r.values.forEach((v, j) => {
      const t = hi === lo ? 0.5 : (v - lo) / (hi - lo);
      const fill = colors[Math.max(0, Math.min(colors.length - 1, Math.floor(t * colors.length)))]!;
      const box = rectAt(left + j * cw, y, cw, rh);
      block(box, fill, "cell", r.label);
      label(fmt(v), box, "value", ink(fill), false, "center", r.label);
    });
  });
  return scene;
}

export function bumpScene(s: BumpState) {
  const { scene, marks, w, h, pad, label, gutter, color, dot } = canvas(s);
  const side = Math.max(gutter(s.rows.map((r) => r.label)), Math.min(w / 3, gutter(s.columns) / 2));
  const step = (w - 2 * side) / (s.columns.length - 1),
    rh = h / (s.rows.length + 1);
  const positions: Pt[][] = s.rows.map(() => []);
  s.columns.forEach((name, j) => {
    const x = side + j * step;
    const span = Math.min(step, 2 * side);
    label(name, rectAt(x - span / 2, 0, span, rh), "period", COLORS.ink, true);
    // Stable input order breaks ties, so two ranks never share a slot.
    s.rows
      .map((r, i) => ({ v: r.values[j]!, i }))
      .sort((a, b) => (s.ascending ? a.v - b.v : b.v - a.v))
      .forEach(({ i }, rank) => positions[i]!.push({ x, y: (rank + 1.5) * rh }));
  });
  positions.forEach((points, i) => {
    const row = s.rows[i]!,
      fill = row.color ?? color(i);
    marks.push({ kind: "path", points, role: "rank", key: row.label, stroke: { color: fill, weight: STROKE.series } });
    const first = points[0]!,
      last = points.at(-1)!;
    label(row.label, rectAt(0, first.y - rh / 2, side - 2 * pad, rh), "start", COLORS.ink, false, "right");
    label(row.label, rectAt(w - side + 2 * pad, last.y - rh / 2, side - 2 * pad, rh), "end", COLORS.ink, false, "left");
  });
  positions.forEach((ps, i) => ps.forEach((p) => dot(p, s.rows[i]!.color ?? color(i), s.rows[i]!.label)));
  return scene;
}

// Linear interpolation at (n-1)p matches Excel QUARTILE.INC.
export function boxStats(values: readonly number[]) {
  if (!values.length || values.some((x) => !Number.isFinite(x))) throw new Error("Expected finite observations");
  const sorted = [...values].sort((a, b) => a - b);
  const q = (p: number) => {
    const t = (sorted.length - 1) * p,
      k = Math.floor(t);
    return sorted[k]! + (sorted[Math.ceil(t)]! - sorted[k]!) * (t - k);
  };
  const q1 = q(0.25),
    median = q(0.5),
    q3 = q(0.75),
    fence = 1.5 * (q3 - q1);
  const inside = sorted.filter((v) => v >= q1 - fence && v <= q3 + fence);
  const low = inside[0]!,
    high = inside.at(-1)!;
  return { q1, median, q3, low, high, outliers: sorted.filter((v) => v < low || v > high) };
}
export function boxPlotScene(s: BoxPlotState) {
  const { scene, w, h, fs, marks, pad, fmt, label, color, block, gutter } = canvas(s);
  const [lo, hi] = extent(s.rows),
    left = gutter(s.rows.map((r) => r.label));
  const axis = fitTicks(
    (k) => linear(lo, hi === lo ? hi + 1 : hi, k),
    w - left,
    (d) => Math.max(0, ...d.ticks.map((v) => measure(fmt(v), { size: fs }).width)),
    fs,
  );
  const margin = Math.min(w / 6, Math.max(0, ...axis.ticks.map((v) => measure(fmt(v), { size: fs }).width)) / 2 + pad);
  const x = scale(axis, left + margin, w - margin).map,
    base = h - 2 * fs,
    rh = base / s.rows.length;
  if (rh <= 0) throw new Error("Box plot needs more height");
  for (const v of axis.ticks) {
    marks.push(line({ x: x(v), y: 0 }, { x: x(v), y: base }, "grid", { color: COLORS.grid, weight: STROKE.grid }));
    label(fmt(v), rectAt(x(v) - margin, base, 2 * margin, h - base), "tick");
  }
  s.rows.forEach((row, i) => {
    const y = rh * (i + 0.5),
      half = rh / 4,
      fill = row.color ?? color(i);
    const { low, high, median, q1, q3, outliers } = boxStats(row.values);
    label(row.label, rectAt(0, i * rh, left - pad, rh), "row", COLORS.ink, false, "left");
    marks.push(line({ x: x(low), y }, { x: x(high), y }, "whisker"));
    for (const v of [low, high]) marks.push(line({ x: x(v), y: y - half / 2 }, { x: x(v), y: y + half / 2 }, "cap"));
    if (q3 > q1) block(rectAt(x(q1), y - half, x(q3) - x(q1), 2 * half), fill, "quartiles", row.label);
    marks.push(
      line({ x: x(median), y: y - half }, { x: x(median), y: y + half }, "median", {
        color: q1 === q3 ? COLORS.ink : ink(fill),
        weight: STROKE.series,
      }),
    );
    for (const v of outliers)
      marks.push({ kind: "disc", role: "outlier", disc: { x: x(v), y, r: pad }, fill: COLORS.ink });
  });
  return scene;
}

export function funnelScene(s: FunnelState) {
  const { scene, w, h, label, fmt, block, pad, gutter, color } = canvas(s);
  const peak = s.items.reduce((v, item) => Math.max(v, item.value), 0);
  const left = gutter(s.items.map((r) => r.label)),
    end = gutter(s.items.map((r) => fmt(r.value)));
  const rh = h / s.items.length;
  s.items.forEach(({ label: name, value, color: fill }, i) => {
    const width = ((w - left - end) * value) / peak,
      y = i * rh;
    if (width > 0) block(rectAt(left + (w - left - end - width) / 2, y, width, rh), fill ?? color(i), "stage", name);
    label(name, rectAt(0, y, left - pad, rh), "stage-label", COLORS.ink, false, "left");
    label(fmt(value), rectAt(w - end + pad, y, end - pad, rh), "value", COLORS.ink, false, "right");
  });
  return scene;
}

export function treemapScene(s: TreemapState) {
  const { scene, w, h, label, fmt, block, color, pad } = canvas(s);
  // Bisect the longer side at the closest balanced prefix, preserving exact area.
  function tile(items: Cell[], box: Rect) {
    if (items.length === 1) {
      const item = items[0]!,
        fill = item.color!;
      block(box, fill, "tile", item.label);
      const gap = Math.min(pad, box.width / 2, box.height / 2);
      label(
        item.label + "\n" + fmt(item.value),
        rectAt(box.left + gap, box.top + gap, box.width - 2 * gap, box.height - 2 * gap),
        "tile-label",
        ink(fill),
        true,
        "center",
        item.label,
      );
      return;
    }
    const total = items.reduce((sum, i) => sum + i.value, 0);
    let k = 1,
      part = items[0]!.value;
    while (k < items.length - 1 && Math.abs(total / 2 - part - items[k]!.value) < Math.abs(total / 2 - part))
      part += items[k++]!.value;
    const { width, height, left, top } = box;
    const vertical = width >= height,
      cut = ((vertical ? width : height) * part) / total;
    tile(items.slice(0, k), rectAt(left, top, vertical ? cut : width, vertical ? height : cut));
    tile(
      items.slice(k),
      vertical ? rectAt(left + cut, top, width - cut, height) : rectAt(left, top + cut, width, height - cut),
    );
  }
  tile(
    s.items
      .map((v, i) => ({ ...v, color: v.color ?? color(i) }))
      .filter((v) => v.value > 0)
      .sort((a, b) => b.value - a.value),
    rectAt(0, 0, w, h),
  );
  return scene;
}

export function smallMultiplesScene(s: SmallMultiplesState) {
  const { scene, marks, w, h, fs, pad, label, fmt, color, dot, block } = canvas(s);
  const [min, max] = extent(s.rows);
  const lo = Math.min(0, min),
    hi = min === 0 && max === 0 ? 1 : Math.max(0, max);
  const n = Math.min(s.rows.length, s.across ?? Math.ceil(Math.sqrt(s.rows.length)));
  const pw = w / n,
    ph = h / Math.ceil(s.rows.length / n),
    head = lineHeight(fs) + 2 * pad;
  if (ph <= 3 * head || pw <= 4 * fs) throw new Error("Small multiples need more space per panel");
  const gutter = Math.min(pw / 3, Math.max(...[lo, hi].map((v) => measure(fmt(v), { size: fs }).width)) + 2 * pad);
  s.rows.forEach((row, i) => {
    const left = (i % n) * pw,
      top = Math.floor(i / n) * ph,
      fill = row.color ?? color(0);
    const y = scale(linear(lo, hi, 2, { min: lo, max: hi }), top + ph - head - fs / 2, top + head + fs / 2).map;
    const cw = (pw - gutter - fs) / s.columns.length;
    label(row.label, rectAt(left, top, pw, head), "panel-title", COLORS.ink, true);
    for (const v of new Set([lo, hi, 0])) {
      marks.push(
        line({ x: left + gutter, y: y(v) }, { x: left + pw - fs, y: y(v) }, "grid", {
          color: COLORS.hairline,
          weight: STROKE.axis,
        }),
      );
      if (v !== 0 || v === lo || v === hi || Math.min(y(lo) - y(0), y(0) - y(hi)) >= head)
        label(fmt(v), rectAt(left, y(v) - head / 2, gutter - pad, head), "tick", COLORS.ink, false, "right");
    }
    const points = row.values.map((v, j) => {
      const x = left + gutter + (j + 0.5) * cw;
      label(s.columns[j]!, rectAt(x - cw / 2, top + ph - head, cw, head), "category");
      if (s.mark === "bar" && v !== 0)
        block(rectAt(x - cw / 4, Math.min(y(v), y(0)), cw / 2, Math.abs(y(v) - y(0))), fill, "bar", row.label);
      return { x, y: y(v) };
    });
    if (s.mark !== "bar") {
      if (points.length > 1)
        marks.push({
          kind: "path",
          role: "panel-line",
          key: row.label,
          points,
          stroke: { color: fill, weight: STROKE.series },
        });
      points.forEach((p) => dot(p, fill, row.label));
    }
  });
  return scene;
}
