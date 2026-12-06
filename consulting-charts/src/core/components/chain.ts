// Parts the process flow and the table share: a chain of a pentagon then chevrons over columns, and group bars
// above a run of columns.
import {
  COLORS,
  EPS,
  OFFICE,
  STROKE,
  type BoxedText,
  type Mark,
  type Rect,
  type TextStyle,
  isDark,
  lineHeight,
  measure,
  rectAt,
} from "../chart/index.ts";
import * as z from "zod";

/** A bar over a run of columns, such as a phase or a workstream; `from` and `to` name its end columns. */
export const SpanGroup = z.strictObject({
  label: z.string(),
  from: z.string(),
  to: z.string(),
  color: z.string().optional(),
});
export type SpanGroup = z.infer<typeof SpanGroup>;

export type Lane<G> = { group: G; a: number; b: number; lane: number };

/** Each group's lane over `names`: wider groups sit higher, and a group takes the first lane where it overlaps none. */
export function lanesOf<G extends { from: string; to: string }>(names: string[], groups: G[]): Lane<G>[] {
  const index = new Map(names.map((s, i) => [s, i]));
  const spans = groups.flatMap((group) => {
    const i = index.get(group.from);
    const j = index.get(group.to);
    return i === undefined || j === undefined ? [] : [{ group, a: Math.min(i, j), b: Math.max(i, j), lane: 0 }];
  });
  spans.sort((x, y) => y.b - y.a - (x.b - x.a));
  const lanes: [number, number][][] = [];
  for (const span of spans) {
    let lane = lanes.findIndex((taken) => taken.every(([x, y]) => span.b < x || span.a > y));
    if (lane < 0) lane = lanes.push([]) - 1;
    lanes[lane]!.push([span.a, span.b]);
    span.lane = lane;
  }
  return spans;
}

export const laneCount = (lanes: Lane<unknown>[]) => lanes.reduce((m, l) => Math.max(m, l.lane + 1), 0);

/** A rounded rect whose corners have a radius of `r`. */
export const rounded = (rect: Rect, r: number) => ({
  preset: "RoundRectangle",
  adjustments: [r / Math.max(EPS, Math.min(rect.width, rect.height))],
});

/** Text white on a dark fill, ink on a light one. */
export const textOn = (fill: string) => (isDark(fill) ? COLORS.onDark : COLORS.ink);

/** Column geometry: each column's left edge and width, and the pad inside a box. */
export type Columns = { xs: number[]; cols: number[]; fs: number; pad: number };

const spanW = (c: Columns, a: number, b: number) => c.xs[b]! + c.cols[b]! - c.xs[a]!;
const inkBox = (box: Rect, pad: number) => rectAt(box.left + pad, box.top + pad, Math.max(0, box.width - 2 * pad), Math.max(0, box.height - 2 * pad));

/**
 * A box filled with `fill` and its label centred in it in bold, white on a dark fill, a pad inside: a table's bar
 * header or block row header, a logo wall's group label.
 */
export function filledLabel(rect: Rect, label: string, style: TextStyle, fill: string, pad: number, role: string, key: string): { mark: Mark; text: BoxedText } {
  return {
    mark: { kind: "rect", role, key, rect, fill },
    text: { text: label, style: { ...style, bold: true, align: "center", color: textOn(fill) }, box: inkBox(rect, pad), ax: 0.5, ay: 0.5, role, key },
  };
}

/** Group bars, one lane `laneH` tall per row from `top`, `gap` apart, filled with the group's colour or `fill`. */
export function groupMarks<G extends SpanGroup>(lanes: Lane<G>[], c: Columns, top: number, laneH: number, gap: number, fill: string) {
  const marks: Mark[] = [];
  const texts: BoxedText[] = [];
  for (const { group, a, b, lane } of lanes) {
    const key = `group:${lane}:${a}`;
    const rect = rectAt(c.xs[a]!, top + lane * (laneH + gap), spanW(c, a, b), laneH);
    const color = group.color ?? fill;
    marks.push({ kind: "rect", role: "group", key, rect, fill: color, ...rounded(rect, c.pad) });
    if (group.label.trim())
      texts.push({ text: group.label, style: { size: c.fs, bold: true, color: textOn(color) }, box: inkBox(rect, c.pad), ax: 0.5, ay: 0.5, role: "group", key });
  }
  return { marks, texts };
}

/** How far a chain step's point reaches at height `h`. */
export const chainDepth = (h: number) => OFFICE.chevronPoint * h;

/** Where a step's label starts inside it: clear of the notch (a pad on the first step) and of the number badge. */
export const chainInset = (i: number, depth: number, pad: number, badge: number) => Math.max(i === 0 ? pad : depth, badge);

/** The height a chain of these labels needs, its labels wrapped in their columns, at least one line and a pad either side. */
export function chainHeight(labels: string[], c: Columns, depth: number, badge: number): number {
  const bold: TextStyle = { size: c.fs, bold: true };
  const one = lineHeight(c.fs) + 2 * c.pad;
  return Math.max(
    one,
    ...labels.map((l, i) => (l.trim() ? measure(l, bold, c.cols[i]! - chainInset(i, depth, c.pad, badge)).height + 2 * c.pad : 0)),
  );
}

export type ChainStep = { label: string; fill: string; outline: boolean };

/**
 * A pentagon then chevrons, each over its column and reaching `depth` into the gap after it, `h` tall from `top`;
 * `badge` > 0 numbers them in discs on their top-left corners.
 */
export function chainMarks(steps: ChainStep[], c: Columns, top: number, h: number, depth: number, badge: number) {
  const marks: Mark[] = [];
  const texts: BoxedText[] = [];
  const { fs, pad } = c;
  steps.forEach((step, i) => {
    const key = `step:${i}`;
    const rect = rectAt(c.xs[i]!, top, c.cols[i]! + depth, h);
    marks.push({
      kind: "rect",
      role: "step",
      key,
      rect,
      preset: i === 0 ? "HomePlate" : "Chevron",
      adjustments: [depth / Math.min(rect.width, rect.height)],
      fill: step.fill,
      stroke: step.outline ? { color: COLORS.ink, weight: STROKE.axis } : undefined,
    });
    const left = rect.left + chainInset(i, depth, pad, badge);
    const label = rectAt(left, rect.top + pad, rect.left + c.cols[i]! - left, h - 2 * pad);
    if (step.label.trim()) texts.push({ text: step.label, style: { size: fs, bold: true, color: textOn(step.fill) }, box: label, ax: 0.5, ay: 0.5, role: "step", key });
    if (badge > 0) {
      const disc = { x: rect.left + badge / 2, y: top, r: badge / 2 };
      marks.push({ kind: "disc", role: "badge", key, disc, fill: COLORS.onDark, stroke: { color: COLORS.ink, weight: STROKE.axis } });
      // The number sits in the square inscribed in the badge.
      const side = badge / Math.SQRT2;
      texts.push({ text: String(i + 1), style: { size: fs, bold: true, color: COLORS.ink }, box: rectAt(disc.x - side / 2, disc.y - side / 2, side, side), ax: 0.5, ay: 0.5, role: "badge", key });
    }
  });
  return { marks, texts };
}
