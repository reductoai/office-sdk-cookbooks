// Guides: axes, titles, legends and break marks. Each measures itself for the layout and then emits marks.
import { type Pt, type Rect, bottom, contains, rectAt, rectsMeet, right } from "./geom.ts";
import { type Candidate, type LabelSpec } from "./labels.ts";
import type { Guide, Side } from "./layout.ts";
import type { Scale } from "./scale.ts";
import type { Dropped, Mark, MarkerShape, Stroke, TextMark } from "./scene.ts";
import { type Measured, type TextStyle, clearance, em, fit, textsMeet, lineHeight, measure, sizesFor } from "./text.ts";
import { COLORS, MAX_LABEL_LINES, SPACE, STROKE } from "./theme.ts";

export const AXIS_STROKE: Stroke = { color: COLORS.ink, weight: STROKE.axis };

/** A text mark for measured text, its box anchored at `at` by fractions of its size (0.5, 0.5 centres it). */
export function textMark(
  m: Measured,
  at: Pt,
  ax: number,
  ay: number,
  style: Omit<TextStyle, "size"> & { color: string },
  role: string,
  key?: string,
): TextMark {
  const box = rectAt(at.x - m.width * ax, at.y - m.height * ay, m.width, m.height);
  return { kind: "text", role, key, box, lines: m.lines, ...(m.runs && { runs: m.runs }), style: { ...style, size: m.size } };
}

export const line = (a: Pt, b: Pt, role: string, stroke: Stroke = AXIS_STROKE, key?: string): Mark => ({
  kind: "line",
  role,
  key,
  seg: [a, b],
  stroke,
});

export type AxisSpec = {
  side: Side;
  /** The axis's scale for a plot; called again whenever the layout moves the plot. */
  scaleFor: (plot: Rect) => Scale;
  format: (v: number, s: Scale) => string;
  fontSize: number;
  /** Where the axis line runs across the plot (default: the plot edge on `side`). */
  at?: (plot: Rect, s: Scale) => number;
  /** Draws the outside tick marks (default true); the labels keep their place. */
  ticks?: boolean;
};

/** A value axis: outside ticks and tick labels, every k-th label kept when they would collide. */
export function axis(spec: AxisSpec) {
  const { side, fontSize: fs } = spec;
  const vertical = side === "left" || side === "right";
  const style = { size: fs };
  const labels = (plot: Rect) => {
    const s = spec.scaleFor(plot);
    const items = s.ticks.map((v) => ({ v, pos: s.map(v), m: measure(spec.format(v, s), style) }));
    const extent = (i: number) => (vertical ? items[i]!.m.height : items[i]!.m.width);
    const space = em(fs, vertical ? 0 : SPACE.tickSpace);
    let every = 1;
    for (let i = 1; i < items.length; i++) {
      const pitch = Math.abs(items[i]!.pos - items[i - 1]!.pos);
      every = Math.max(every, Math.ceil(((extent(i) + extent(i - 1)) / 2 + space) / Math.max(1e-9, pitch)));
    }
    return { s, items: items.map((it, i) => ({ ...it, shown: i % every === 0 })) };
  };
  const reach = SPACE.tick + em(fs, SPACE.pad);
  const guide: Guide = {
    side,
    size: (plot) => {
      const { items } = labels(plot);
      const ms = items.filter((x) => x.shown).map((x) => x.m);
      return reach + Math.max(0, ...ms.map((m) => (vertical ? m.width : m.height)));
    },
    overhang: (plot) => {
      const { items } = labels(plot);
      const [lo, hi] = vertical ? [plot.top, plot.top + plot.height] : [plot.left, plot.left + plot.width];
      let a = 0;
      let b = 0;
      for (const it of items.filter((x) => x.shown)) {
        const half = (vertical ? it.m.height : it.m.width) / 2;
        a = Math.max(a, lo - (it.pos - half));
        b = Math.max(b, it.pos + half - hi);
      }
      return [a, b];
    },
  };
  /** The axis's marks; a tick label that would come too near a box in `avoid` (another axis's labels) is left out. */
  const marks = (plot: Rect, avoid: Rect[] = []): Mark[] => {
    const { s, items } = labels(plot);
    const edge = { left: plot.left, right: plot.left + plot.width, top: plot.top, bottom: plot.top + plot.height }[side];
    const base = spec.at?.(plot, s) ?? edge;
    const out = side === "left" || side === "top" ? -1 : 1;
    const ax = side === "left" ? 1 : side === "right" ? 0 : 0.5;
    const ay = side === "top" ? 1 : side === "bottom" ? 0 : 0.5;
    const align = side === "left" ? "right" : side === "right" ? "left" : "center";
    return items.flatMap(({ v, pos, m, shown }) => {
      const p = (d: number): Pt => (vertical ? { x: edge + out * d, y: pos } : { x: pos, y: base + out * d });
      const tick: Mark[] = spec.ticks === false ? [] : [{ ...line(vertical ? { x: edge, y: pos } : { x: pos, y: base }, p(SPACE.tick), "tick"), name: "cc-tick" }];
      const label = textMark(m, p(reach), ax, ay, { color: COLORS.ink, align }, "tick-label", String(v));
      return shown && !avoid.some((r) => textsMeet(r, fs, label.box, fs)) ? [...tick, label] : tick;
    });
  };
  return { guide, marks, labels };
}

export type CategoryAxisSpec = {
  side: Side;
  /** A null text keeps its category's room but draws nothing (a hidden label). */
  texts: (string | null)[];
  /** Each label's slot along the side, [start, end], for a plot: its band's step, or halfway to its neighbours. */
  slots: (plot: Rect) => [number, number][];
  fontSize: number;
  role: string;
  keys?: string[];
  bold?: boolean;
  /** From the plot's edge (or a bar's end) to the labels; default SPACE.pad em. */
  gap?: number | ((plot: Rect) => number);
  /** Where each category's bar ends, when bars stop short of the plot's edge (totals over columns). */
  ends?: (plot: Rect) => number[];
  /** Beside a left or right side: the widest a label may be. */
  maxWidth?: number;
  /** Beside a left or right side, labels align toward the plot (`near`, row names) or away from it (`far`, numbers). */
  align?: "near" | "far";
};

/**
 * Labels along a category side (names under columns, totals over them, row names beside bars): one per category,
 * centred in its slot. All take the largest shrink step at which every label fits its slot; failing that, labels
 * alternate between two rows; failing that, the largest step at which every label that fits its slot at all does, and
 * one that never fits stands in a second row at that step. When none fits, every k-th label at the smallest step. `specs` go into the chart's one
 * placement call.
 */
export function categoryAxis(spec: CategoryAxisSpec) {
  const { side, fontSize: fs, role } = spec;
  const vertical = side === "left" || side === "right";
  const out = side === "left" || side === "top" ? -1 : 1;
  const wide = spec.maxWidth ?? Infinity;
  const gapAt = (plot: Rect) => (typeof spec.gap === "function" ? spec.gap(plot) : (spec.gap ?? em(fs, SPACE.pad)));
  const measureIn = (i: number, size: number, room: number) => {
    // A label keeps its clearance from its neighbours, so it fits a room a clearance wider than itself.
    const c = clearance(size);
    const m = measure(spec.texts[i]!, { size, bold: spec.bold }, vertical ? wide : room - c.x);
    return (vertical ? m.height + c.y : m.width + c.x) <= room && m.width <= wide && m.lines.length <= MAX_LABEL_LINES ? m : null;
  };
  /**
   * The labels drawn, their shapes and rows. A label too wide for its slot at every step stands in a second row on
   * one line, where it may reach over its neighbours' slots if the placer finds it clear.
   */
  const shown = (plot: Rect): Map<number, { m: Measured; row: number } | null> => {
    const slots = spec.slots(plot);
    const idx = slots.flatMap((_s, i) => (spec.texts[i] == null ? [] : [i]));
    const sizes = sizesFor(fs);
    const least = sizes.at(-1)!;
    const fitting = idx.filter((i) => measureIn(i, least, slots[i]![1] - slots[i]![0]));
    // Not all fit their own slot: alternate two rows, each label with the room up to its neighbours' middles.
    if (!vertical && idx.length > 1 && fitting.length < idx.length) {
      const mid = slots.map(([p, q]) => (p + q) / 2);
      const room = (j: number) => {
        const i = idx[j]!;
        const [p, q] = [idx[j - 1], idx[j + 1]].map((h, k) => (h === undefined ? slots[i]![k]! : mid[h]!));
        return q! - p!;
      };
      const size = sizes.find((z) => idx.every((i, j) => measureIn(i, z, room(j))));
      if (size !== undefined) return new Map(idx.map((i, j) => [i, { m: measureIn(i, size, room(j))!, row: j % 2 }]));
    }
    if (fitting.length) {
      // The largest step at which every label that fits at all fits; one that never fits is left out.
      const size = sizes.find((z) => fitting.every((i) => measureIn(i, z, slots[i]![1] - slots[i]![0]))) ?? least;
      return new Map(
        idx.map((i) => {
          const m = fitting.includes(i) ? measureIn(i, size, slots[i]![1] - slots[i]![0]) : null;
          if (m) return [i, { m, row: 0 }];
          return [i, vertical ? null : { m: measure(spec.texts[i]!, { size, bold: spec.bold }), row: 1 }];
        }),
      );
    }
    // None fits its own slot: every k-th label, each with the room up to its shown neighbours.
    const mid = slots.map(([p, q]) => (p + q) / 2);
    for (let k = 2; k <= idx.length; k++) {
      const pick = idx.filter((_i, j) => j % k === 0);
      const ms = pick.map((i, j) => {
        const near = [pick[j - 1], pick[j + 1]].flatMap((h) => (h === undefined ? [] : [Math.abs(mid[h]! - mid[i]!)]));
        return measureIn(i, least, near.length ? Math.min(...near) : vertical ? plot.height : plot.width);
      });
      if (ms.every(Boolean)) return new Map(pick.map((i, j) => [i, { m: ms[j]!, row: 0 }]));
    }
    return new Map(idx.map((i) => [i, null]));
  };
  const specs = (plot: Rect): LabelSpec[] => {
    const slots = spec.slots(plot);
    const ends = spec.ends?.(plot);
    const gap = gapAt(plot);
    const ms = shown(plot);
    const column = Math.max(0, ...[...ms.values()].map((e) => e?.m.width ?? 0));
    const rowPitch = Math.max(0, ...[...ms.values()].map((e) => (e?.row ? 0 : (e?.m.height ?? 0) + clearance(e?.m.size ?? 0).y)));
    const edgeOf = { left: plot.left, right: right(plot), top: plot.top, bottom: bottom(plot) }[side];
    return [...ms].map(([i, e]) => {
      const m = e?.m ?? measure(spec.texts[i]!, { size: sizesFor(fs).at(-1)!, bold: spec.bold });
      const mid = (slots[i]![0] + slots[i]![1]) / 2;
      const edge = (ends?.[i] ?? edgeOf) + out * (gap + (e?.row ? rowPitch : 0));
      let box: Rect;
      let align: Candidate["align"] = "center";
      if (vertical) {
        const far = spec.align === "far";
        const left = side === "left" ? (far ? edge - column : edge - m.width) : far ? edge + column - m.width : edge;
        align = (side === "left") !== far ? "right" : "left";
        box = rectAt(left, mid - m.height / 2, m.width, m.height);
      } else {
        box = rectAt(mid - m.width / 2, out > 0 ? edge : edge - m.height, m.width, m.height);
      }
      const candidates = e ? [{ box, text: m, align, cost: 0 }] : [];
      return { id: `${role}:${String(i).padStart(4, "0")}`, text: spec.texts[i]!, key: spec.keys?.[i], role, color: COLORS.ink, bold: spec.bold, priority: 1, candidates, home: box };
    });
  };
  const boxes = (plot: Rect) => specs(plot).flatMap((s) => s.candidates.map((c) => c.box));
  const guide: Guide = {
    side,
    size: (plot) => {
      const reach = boxes(plot).map((b) =>
        side === "left" ? plot.left - b.left : side === "right" ? right(b) - right(plot) : side === "top" ? plot.top - b.top : bottom(b) - bottom(plot),
      );
      return Math.max(0, ...reach);
    },
    overhang: (plot) => {
      const bs = boxes(plot);
      return vertical
        ? [Math.max(0, ...bs.map((b) => plot.top - b.top)), Math.max(0, ...bs.map((b) => bottom(b) - bottom(plot)))]
        : [Math.max(0, ...bs.map((b) => plot.left - b.left)), Math.max(0, ...bs.map((b) => right(b) - right(plot)))];
    },
  };
  return { guide, specs };
}

/**
 * Text set in a box (a table cell, a chevron, an agenda row): wrapped to the box's width, shrunk down the ladder until
 * it fits, anchored at fractions (ax, ay) of the box. Dropped, with the reason, when no size fits.
 */
export function boxText(
  text: string,
  style: TextStyle & { color: string },
  box: Rect,
  ax: number,
  ay: number,
  role: string,
  key?: string,
): { mark: TextMark } | { dropped: Dropped } {
  const m = fit(text, style, box.width, Infinity, box.height);
  if (!m) return { dropped: { text, box, reason: `does not fit its ${role} box` } };
  const at = { x: box.left + box.width * ax, y: box.top + box.height * ay };
  return { mark: textMark(m, at, ax, ay, style, role, key) };
}

/** A text in a box; texts of one `sizeGroup` (by default their role) share a size. */
export type BoxedText = { text: string; style: TextStyle & { color: string }; box: Rect; ax: number; ay: number; role: string; key?: string; sizeGroup?: string };

/**
 * `boxText` for many, with one size per size group (by default per role): the largest step at which every text of
 * the group that fits its box at all does.
 */
export function boxTexts(items: BoxedText[]): { marks: TextMark[]; dropped: Dropped[] } {
  const size = new Map<string, number>();
  const group = (it: BoxedText) => it.sizeGroup ?? it.role;
  for (const it of items) {
    const m = fit(it.text, it.style, it.box.width, Infinity, it.box.height);
    if (m) size.set(group(it), Math.min(size.get(group(it)) ?? Infinity, m.size));
  }
  const out = items.map((it) => boxText(it.text, { ...it.style, size: size.get(group(it)) ?? it.style.size }, it.box, it.ax, it.ay, it.role, it.key));
  return { marks: out.flatMap((r) => ("mark" in r ? [r.mark] : [])), dropped: out.flatMap((r) => ("dropped" in r ? [r.dropped] : [])) };
}


/** Axis break marks: two short parallel slashes across an axis at (x, y), in a gap `gap` long; vertical by default. */
export function breakMarks(x: number, y: number, gap: number, horizontal = false): Mark[] {
  // The slashes stand at the quarter points of the gap, each as wide as the gap and leaning a third of it.
  return [-gap / 4, gap / 4].map((d) =>
    horizontal
      ? line({ x: x + d - gap / 6, y: y + gap / 2 }, { x: x + d + gap / 6, y: y - gap / 2 }, "break")
      : line({ x: x - gap / 2, y: y + d + gap / 6 }, { x: x + gap / 2, y: y + d - gap / 6 }, "break"),
  );
}

/** A Harvey ball: an outlined disc, filled when whole, under a wedge for the done share clockwise from 12 o'clock. */
export function harveyBall(c: Pt, r: number, done: number, color: string, key?: string): Mark[] {
  const f = Math.max(0, Math.min(1, done));
  const stroke = { color, weight: STROKE.axis };
  const disc: Mark = { kind: "disc", role: "harvey", key, disc: { ...c, r }, fill: f >= 1 ? color : COLORS.paper, stroke };
  if (f <= 0 || f >= 1) return [disc];
  // DrawingML pie angles: degrees clockwise from 3 o'clock, so 12 o'clock is 270.
  const box = rectAt(c.x - r, c.y - r, 2 * r, 2 * r);
  return [disc, { kind: "rect", role: "harvey", key, rect: box, preset: "Pie", adjustments: [270, (270 + f * 360) % 360], fill: color, stroke }];
}

/** A legend entry; `draw` replaces the swatch with its own marks, centred on `c` in a square of side `size`. */
export type LegendItem = { text: string; color: string; swatch: MarkerShape; draw?: (c: Pt, size: number) => Mark[] };

/**
 * A legend: a swatch and a name per entry, names wrapped to `maxWidth`. A column by default; `flow` sets the entries
 * in rows, left to right, a new row when one is full.
 */
export function legend(items: LegendItem[], fs: number, maxWidth: number, flow = false) {
  const sw = em(fs, SPACE.swatch);
  const indent = sw + em(fs, SPACE.pad);
  const gap = em(fs, SPACE.pad);
  const across = em(fs, SPACE.gap);
  let [x, y, rowH, width] = [0, 0, 0, 0];
  const rows = items.map((it) => {
    const m = measure(it.text, { size: fs }, maxWidth - indent);
    const w = indent + m.width;
    if (!flow || (x > 0 && x + w > maxWidth)) [x, y] = [0, y + (rowH ? rowH + gap : 0)];
    if (!flow || x === 0) rowH = 0;
    const at = { x, y };
    rowH = Math.max(rowH, m.height);
    width = Math.max(width, x + w);
    x += w + across;
    return { it, m, at };
  });
  const height = rows.length ? y + rowH : 0;
  const marks = (at: Pt): Mark[] =>
    rows.flatMap(({ it, m, at: o }) => {
      const y = at.y + o.y;
      const c = { x: at.x + o.x + sw / 2, y: y + lineHeight(fs) / 2 };
      const swatch: Mark = it.draw
        ? { kind: "group", name: it.text, role: "legend-swatch", key: it.text, marks: it.draw(c, sw) }
        : it.swatch === "circle"
          ? { kind: "disc", role: "legend-swatch", key: it.text, disc: { ...c, r: sw / 2 }, fill: it.color }
          : { kind: "marker", role: "legend-swatch", key: it.text, at: c, shape: it.swatch, size: sw, color: it.color };
      const text = textMark(m, { x: at.x + o.x + indent, y }, 0, 0, { color: COLORS.ink, align: "left" }, "legend", it.text);
      return [swatch, text];
    });
  return { width, height, marks };
}

/**
 * Keeps the entries of a guide (marks sharing a key: a swatch and its name) whose text lies inside `room`; the
 * others are dropped whole, with `reason`. For a legend taller or wider than the space it was given.
 */
export function fitEntries(marks: Mark[], room: Rect, reason: string): { marks: Mark[]; dropped: Dropped[] } {
  const out = new Set<string | Mark>(
    marks.filter((m): m is TextMark => m.kind === "text" && !contains(room, m.box)).map((m) => m.key ?? m),
  );
  const dropped = marks
    .filter((m): m is TextMark => m.kind === "text" && out.has(m.key ?? m))
    .map((m) => ({ text: m.lines.join(" "), box: m.box, reason }));
  return { marks: marks.filter((m) => !out.has(m.key ?? m)), dropped };
}
