import { groupFallback, type ComponentFallback } from "@reductoai/pptx/components";
import type { Slide } from "@reductoai/pptx/officejs";

/** think-cell labels use the deck's theme body font, so a chart follows its template. */
export const THEME_FONT = "+mn-lt";

/** think-cell's default label size: its template text is 14pt. */
export const DEFAULT_FONT_SIZE = 14;

/** A chart's label size, from its fontSize setting. */
export const fontSizeOf = (state: { fontSize?: number }) => state.fontSize ?? DEFAULT_FONT_SIZE;

/** The block the chart reads, 0-based and inclusive, with its header in row `r1`. */
export type SheetRange = { sheet: number; r1: number; c1: number; r2: number; c2: number };

/** A chart's own workbook: its `.xlsx` lives in OPFS under `id`, and the chart reads `range`. */
/** The chart's block in its workbook; `id` names a copy in browser storage from before decks carried the workbook. */
export type Datasheet = { id?: string; range: SheetRange };

export const PALETTES = {
  navy: {
    label: "Navy",
    series: ["#1E3A5F", "#2E6F9E", "#7CB4D8", "#CBD5E1"],
    total: "#2563EB",
    stepSeries: ["#64748B", "#CBD5E1"],
  },
  emerald: {
    label: "Emerald",
    series: ["#064E3B", "#059669", "#6EE7B7", "#D1FAE5"],
    total: "#047857",
    stepSeries: ["#475569", "#CBD5E1"],
  },
  crimson: {
    label: "Crimson",
    series: ["#7F1D1D", "#DC2626", "#FCA5A5", "#E2E8F0"],
    total: "#B91C1C",
    stepSeries: ["#52525B", "#D4D4D8"],
  },
  coral: {
    label: "Coral",
    series: ["#E06666", "#D1D5DB", "#4B5563", "#A61C1C"],
    total: "#A61C1C",
    stepSeries: ["#4B5563", "#D1D5DB"],
  },
  slate: {
    label: "Executive Slate",
    series: ["#0F172A", "#334155", "#64748B", "#CBD5E1"],
    total: "#0F172A",
    stepSeries: ["#334155", "#94A3B8"],
  },
} as const;

export type PaletteKey = keyof typeof PALETTES;

/** A colour for text on white: a pale series colour darkens until it reads. */
export function legible(hex: string): string {
  const c = hex.replace("#", "");
  if (c.length < 6) return hex;
  const rgb = [0, 2, 4].map((i) => parseInt(c.slice(i, i + 2), 16));
  const lum = 0.299 * rgb[0]! + 0.587 * rgb[1]! + 0.114 * rgb[2]!;
  if (lum <= 160) return hex;
  const k = 160 / lum;
  return (
    "#" +
    rgb
      .map((v) =>
        Math.round(v * k)
          .toString(16)
          .padStart(2, "0"),
      )
      .join("")
      .toUpperCase()
  );
}

export function isDark(hex: string): boolean {
  const c = hex.replace("#", "");
  if (c.length < 6) return false;
  const r = parseInt(c.slice(0, 2), 16);
  const g = parseInt(c.slice(2, 4), 16);
  const b = parseInt(c.slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b < 150;
}

/** Decimal mark and thousands separator for every number a chart prints. */
export type NumberFormat = { decimal: "." | ","; group: "" | "," | "." | " " | "\u202f" };

export const DEFAULT_NUMBER_FORMAT: NumberFormat = { decimal: ".", group: "" };

/** Fields every chart state takes besides its own. */
export type ChartCommon = {
  /** Decimal mark and thousands separator of the chart's labels; default "." and none. */
  numberFormat?: Partial<NumberFormat>;
};

// Set only for the span of one synchronous render, so two charts never share it.
let numberFormat: NumberFormat = DEFAULT_NUMBER_FORMAT;

/** Runs a synchronous render with `f` as the number format of every number it prints or reads. */
export function withNumberFormat<T>(f: Partial<NumberFormat> | undefined, run: () => T): T {
  const prev = numberFormat;
  numberFormat = { ...DEFAULT_NUMBER_FORMAT, ...f };
  try {
    return run();
  } finally {
    numberFormat = prev;
  }
}

/** A chart's group fallback, drawn in the chart's own number format. */
export function chartFallback<S extends object>(
  state: S,
  build: (slide: Slide) => void,
): Promise<ComponentFallback> {
  const { numberFormat } = state as ChartCommon;
  return groupFallback((slide) => withNumberFormat(numberFormat, () => build(slide)));
}

/** Applies the number format to a plain "1234.5" digit string. */
export function localizeDigits(s: string): string {
  const [int = "", frac] = s.split(".");
  const { decimal, group } = numberFormat;
  const grouped = group && int.length > 3 ? int.replace(/\B(?=(\d{3})+$)/g, group) : int;
  return frac === undefined ? grouped : grouped + decimal + frac;
}

/** Reads a printed number back, whatever its prefix, suffix and separators. */
export function parseShown(text: string): number {
  const { decimal, group } = numberFormat;
  let s = group ? text.split(group).join("") : text;
  if (decimal === ",") s = s.replace(/,/g, ".");
  return Number(s.replace(/[^\d.-]/g, ""));
}

export function fmtVal(n: number, prefix = "", suffix = "", decimals?: number): string {
  const sign = n < 0 ? "-" : "";
  const abs = Math.abs(n);
  const s =
    decimals !== undefined
      ? abs.toFixed(decimals)
      : Number.isInteger(abs)
        ? String(abs)
        : abs.toFixed(1);
  return `${sign}${prefix}${localizeDigits(s)}${suffix}`;
}

/** think-cell's default number format: as many decimals as the most precise datasheet cell, at most 2. */
export function dataDecimals(values: Iterable<number | null | undefined>): number {
  let d = 0;
  for (const v of values) {
    if (typeof v !== "number" || !Number.isFinite(v)) continue;
    while (d < 2 && Math.abs(v * 10 ** d - Math.round(v * 10 ** d)) > 1e-6) d++;
  }
  return d;
}

/** CAGR periods: the year difference when both category labels are years (2024, 2030E, FY2027), else the step count. */
export function cagrPeriods(fromLabel: string, toLabel: string, steps: number): number {
  const year = (l: string) => /^(?:FY)?(\d{4})[A-Z]?$/i.exec(l.trim())?.[1];
  const a = year(fromLabel);
  const b = year(toLabel);
  return a && b && a !== b ? Math.abs(Number(b) - Number(a)) : steps;
}

export function fmtSignedPct(ratio: number, decimals = 1): string {
  const pct = ratio * 100;
  const sign = pct > 0 ? "+" : "";
  const body = decimals === 0 ? String(Math.round(pct)) : localizeDigits(pct.toFixed(decimals));
  return `${sign}${body}%`;
}

export function addLabel(
  slide: Slide,
  text: string,
  box: { left: number; top: number; width: number; height: number },
  opts: {
    size: number;
    color: string;
    bold?: boolean;
    font?: string;
    align?: "Left" | "Center" | "Right";
    valign?: "Top" | "Middle" | "Bottom";
    /** Whether text wraps at spaces; a single word never wraps, so it cannot break mid-word. */
    wrap?: boolean;
  },
) {
  const { size, box: fitted } = keepWords(text, box, opts);
  const tb = slide.shapes.addTextBox(text, fitted);
  tb.fill.clear();
  tb.lineFormat.visible = false;
  const tf = tb.textFrame;
  tf.leftMargin = 1;
  tf.rightMargin = 1;
  tf.topMargin = 0;
  tf.bottomMargin = 0;
  tf.wordWrap = opts.wrap ?? /\s/.test(text.trim());
  tf.verticalAlignment = opts.valign ?? "Middle";
  tf.textRange.paragraphFormat.horizontalAlignment = opts.align ?? "Center";
  Object.assign(tf.textRange.font, {
    name: opts.font ?? THEME_FONT,
    size,
    color: opts.color,
    bold: opts.bold ?? false,
  });
  return tb;
}

/** The largest size up to `size` at which the longest word of `text` fits `width`. */
export function wordFit(text: string, width: number, size: number, bold = false): number {
  const longest = Math.max(1e-9, ...text.split(/\s+/).map((w) => textWidth(w, size, bold)));
  return longest <= width ? size : (size * width) / longest;
}

/** Shrinks a label up to 20% and then widens its box, so its longest word never breaks across lines. */
function keepWords(
  text: string,
  box: Rect,
  opts: { size: number; bold?: boolean; align?: "Left" | "Center" | "Right" },
): { size: number; box: Rect } {
  const inner = box.width - 2;
  const fit = wordFit(text, inner, opts.size, opts.bold);
  if (fit >= opts.size) return { size: opts.size, box };
  const size = Math.max(Math.min(opts.size, 6), opts.size * 0.8, fit);
  const grow = (inner * size) / fit - inner + 0.5;
  if (grow <= 0) return { size, box };
  const shift = opts.align === "Left" ? 0 : opts.align === "Right" ? grow : grow / 2;
  return { size, box: { ...box, left: box.left - shift, width: box.width + grow } };
}

export type Pt = { x: number; y: number };

/** A point a universal connector can attach to, in the element's own points. */
export type ConnectPoint = Pt & { id: string; label: string };

const BOX_POINTS: [string, string, number, number][] = [
  ["box:tl", "Top left corner", 0, 0],
  ["box:t", "Top centre", 0.5, 0],
  ["box:tr", "Top right corner", 1, 0],
  ["box:r", "Right centre", 1, 0.5],
  ["box:br", "Bottom right corner", 1, 1],
  ["box:b", "Bottom centre", 0.5, 1],
  ["box:bl", "Bottom left corner", 0, 1],
  ["box:l", "Left centre", 0, 0.5],
];

/** The corners and edge centres of an element's box: every element offers these. */
export function boxPoints(w: number, h: number): ConnectPoint[] {
  return BOX_POINTS.map(([id, label, fx, fy]) => ({ id, label, x: fx * w, y: fy * h }));
}

export type Rect = { left: number; top: number; width: number; height: number };

/** Whether two boxes share more than a hairline of area. */
export function boxesMeet(a: Rect, b: Rect, slack = 0.5): boolean {
  return (
    Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left) > slack &&
    Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top) > slack
  );
}

/** How many lines `text` word-wraps to in a box `width` wide, as PowerPoint wraps: a word wider than the box breaks. */
export function wrapLines(text: string, size: number, width: number, bold = false): number {
  const space = textWidth(" ", size, bold);
  let lines = 0;
  for (const para of text.split(/\r?\n|\r/)) {
    let x = Infinity;
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const w = textWidth(word, size, bold);
      if (x + space + w <= width) x += space + w;
      else {
        lines += Math.max(1, Math.ceil(w / Math.max(1e-9, width)));
        x = w > width ? w % width : w;
      }
    }
    if (x === Infinity) lines += 1;
  }
  return Math.max(1, lines);
}

/** The largest size from `size` down to `floor` at which `text` wraps to at most `maxLines` lines within `height`. */
export function fitWrapped(
  text: string,
  size: number,
  width: number,
  opts: {
    height?: number;
    maxLines?: number;
    floor?: number;
    lineGap?: number;
    bold?: boolean;
  } = {},
): { size: number; lines: number; height: number } {
  const { height = Infinity, maxLines = Infinity, floor = 6, lineGap = 1.2, bold = false } = opts;
  let fs = size;
  let lines = wrapLines(text, fs, width, bold);
  while (fs > floor && (lines > maxLines || lines * fs * lineGap > height)) {
    fs = Math.max(floor, fs - 0.5);
    lines = wrapLines(text, fs, width, bold);
  }
  return { size: fs, lines, height: lines * fs * lineGap };
}

export const shrinkFloor = (fs: number, ratio = 0.7) => Math.max(6, fs * ratio);

/** Labels a layout chose not to draw, kept only while a harness turns it on. */
export const dropTrace: {
  on: boolean;
  items: { text: string; box: Rect; why: string; fill?: string }[];
} = {
  on: false,
  items: [],
};

/** Records a label left out and where it would have gone. */
/** fill: the color the label would sit on, when it belongs inside a shape. */
export function noteDropped(text: string, box: Rect, why: string, fill?: string): void {
  if (dropTrace.on) dropTrace.items.push({ text, box, why, fill });
}

/** The largest size up to `size` (at least 6) at which `text` word-wraps inside a box. */
export function fitText(
  text: string,
  size: number,
  width: number,
  height: number,
  bold = false,
): number {
  // Slack: the theme face runs a little wider than Arial on some words.
  const inner = (width - 3) / 1.04;
  return fitWrapped(text, Math.max(6, wordFit(text, inner, size, bold)), inner, { height, bold })
    .size;
}

// Arial advance widths in 1/1000 em for U+0020..U+007E.
const ARIAL = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556,
  556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667,
  611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667,
  667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500,
  222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
];
// Arial Bold, same range.
const ARIAL_BOLD = [
  278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556,
  556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667,
  611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667,
  667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556,
  278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584,
];
const ARIAL_WIDE: Record<string, number> = { "—": 1000, "…": 1000, "•": 350, "×": 584, "–": 556 };

/** The advance width of `text` in points from Arial's glyph widths, which bound Aptos and Calibri from above. */
export function textWidth(text: string, size: number, bold = false): number {
  const table = bold ? ARIAL_BOLD : ARIAL;
  let units = 0;
  for (const ch of text) {
    const code = ch.codePointAt(0)!;
    units += code >= 32 && code < 127 ? table[code - 32]! : (ARIAL_WIDE[ch] ?? 556);
  }
  return (units / 1000) * size;
}

/** A straight line from `p` to `q`, flipped so its end sits at `q`; `arrow` puts a head there. */
export function addSegment(slide: Slide, p: Pt, q: Pt, opts: { arrow?: boolean } = {}) {
  const left = Math.min(p.x, q.x);
  const top = Math.min(p.y, q.y);
  const line = slide.shapes.addLine("Straight", {
    left,
    top,
    width: Math.abs(q.x - p.x),
    height: Math.abs(q.y - p.y),
  });
  const flipped = (q.x - p.x) * (q.y - p.y) < 0;
  if (flipped) line.flip("Vertical");
  if (opts.arrow) {
    const startY = flipped ? top + Math.abs(q.y - p.y) : top;
    const startsAtQ = Math.abs(q.x - left) < 0.01 && Math.abs(q.y - startY) < 0.01;
    const lf = line.lineFormat;
    if (startsAtQ) {
      lf.beginArrowheadStyle = "Triangle";
      lf.beginArrowheadLength = "Medium";
      lf.beginArrowheadWidth = "Medium";
    } else {
      lf.endArrowheadStyle = "Triangle";
      lf.endArrowheadLength = "Medium";
      lf.endArrowheadWidth = "Medium";
    }
  }
  return line;
}
