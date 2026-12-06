// The one text measurer. What it measures is what emit draws: no insets, lines as measured, LINE_HEIGHT apart.
import { type Rect, bottom, right } from "./geom.ts";
import { CLEARANCE, LINE_HEIGHT, MAX_LABEL_LINES, MIN_FONT, SHRINK } from "./theme.ts";

export type TextStyle = {
  size: number;
  bold?: boolean;
  color?: string;
  align?: "left" | "center" | "right";
  /** `**words**` in the text set those words bold: measured with the bold widths, drawn as bold runs. */
  inline?: boolean;
};

/** A stretch of one line in one weight. */
export type Run = { text: string; bold: boolean };

/** Measured text; `runs` holds each line's runs when the text has inline bold. */
export type Measured = { lines: string[]; width: number; height: number; size: number; runs?: Run[][] };

export const lineHeight = (size: number) => size * LINE_HEIGHT;
export const em = (size: number, n: number) => size * n;

/** The room text of this size keeps from other text, across and down. */
export const clearance = (size: number) => ({ x: em(size, CLEARANCE.x), y: em(size, CLEARANCE.y) });

/**
 * The one text-on-text test: whether two text boxes (each with its font size) stand closer than their clearance, the
 * mean of each one's. `slack` forgives that much of it.
 */
export function textsMeet(a: Rect, sa: number, b: Rect, sb: number, slack = SLACK): boolean {
  const c = clearance((sa + sb) / 2);
  const gx = Math.max(b.left - right(a), a.left - right(b));
  const gy = Math.max(b.top - bottom(a), a.top - bottom(b));
  return gx < c.x - slack && gy < c.y - slack;
}

// Aptos advance widths in 1/1000 em for U+0020..U+007E, from Office's Aptos.ttf and Aptos-Bold.ttf.
const APTOS = [
  203, 293, 370, 537, 534, 826, 643, 210, 293, 293, 457, 534, 286, 340, 286, 339, 534, 534, 534,
  534, 534, 534, 534, 534, 534, 534, 286, 286, 534, 534, 534, 501, 895, 589, 604, 692, 686, 556,
  524, 708, 707, 260, 331, 568, 500, 790, 706, 732, 577, 732, 606, 566, 479, 681, 585, 892, 553,
  540, 516, 294, 339, 294, 534, 460, 552, 531, 561, 525, 561, 527, 301, 484, 551, 239, 239, 487,
  260, 853, 551, 552, 561, 561, 334, 486, 323, 559, 452, 721, 442, 452, 438, 294, 270, 294, 534,
];
const APTOS_BOLD = [
  203, 293, 420, 537, 534, 841, 677, 232, 293, 293, 457, 534, 300, 340, 300, 387, 534, 534, 534,
  534, 534, 534, 534, 534, 534, 534, 300, 300, 534, 534, 534, 518, 900, 620, 619, 707, 707, 573,
  537, 718, 729, 294, 367, 623, 512, 821, 723, 737, 605, 737, 634, 598, 505, 696, 617, 940, 599,
  586, 547, 337, 387, 337, 534, 460, 552, 552, 586, 549, 586, 556, 335, 511, 579, 268, 268, 534,
  296, 889, 579, 573, 586, 586, 369, 516, 355, 582, 494, 761, 495, 494, 466, 337, 270, 337, 534,
];

// Wider characters outside ASCII; any other takes a digit's width.
const WIDE: Record<string, number> = { "—": 1000, "…": 1000, "•": 350, "×": 584, "–": 556 };
// Characters Intl prints in numbers, measured as the ASCII glyph of the same advance: the no-break and narrow
// no-break spaces some locales group with (fr-FR, sv-SE), the typographic apostrophe of de-CH, the minus sign of
// sv-SE, and the invisible direction marks around Arabic numbers.
const SAME_AS: Record<string, string> = { "\u00a0": " ", "\u202f": " ", "\u2009": " ", "\u2019": "'", "\u2212": "+" };
const ZERO_WIDTH = new Set(["\u200e", "\u200f", "\u061c"]);

// Where a line may break: spaces, but not the no-break ones (U+00A0, U+2007, U+202F) that group a number's digits.
const BREAK = /[ \t\u1680\u2000-\u2006\u2008-\u200a\u205f\u3000]+/;

const hasInline = (text: string, style: TextStyle) => !!style.inline && text.includes("**");

/** A paragraph's words, each as its runs: `**` toggles bold, and a bold stretch may span words. */
function richWords(para: string): Run[][] {
  const words: Run[][] = [];
  let word: Run[] = [];
  let bold = false;
  for (let i = 0; i < para.length; i++) {
    if (para.startsWith("**", i)) {
      bold = !bold;
      i++;
    } else if (BREAK.test(para[i]!)) {
      if (word.length) words.push(word);
      word = [];
    } else if (word.at(-1)?.bold === bold) word.at(-1)!.text += para[i];
    else word.push({ text: para[i]!, bold });
  }
  if (word.length) words.push(word);
  return words;
}

/** Two run lists joined by a space, bold when both sides are; neighbours of one weight merge. */
function joinRuns(a: Run[], b: Run[]): Run[] {
  const out = a.map((r) => ({ ...r }));
  const add = (r: Run) => {
    const last = out.at(-1);
    if (last && last.bold === r.bold) last.text += r.text;
    else out.push({ ...r });
  };
  add({ text: " ", bold: !!a.at(-1)?.bold && !!b[0]?.bold });
  b.forEach(add);
  return out;
}

const runsWidth = (runs: Run[], style: TextStyle) =>
  runs.reduce((w, r) => w + lineWidth(r.text, { size: style.size, bold: style.bold || r.bold }), 0);

/** The advance width of one line. */
export function lineWidth(text: string, style: TextStyle): number {
  if (hasInline(text, style)) {
    const words = richWords(text);
    return words.length ? runsWidth(words.reduce(joinRuns), style) : 0;
  }
  const table = style.bold ? APTOS_BOLD : APTOS;
  let units = 0;
  for (const c of text) {
    if (ZERO_WIDTH.has(c)) continue;
    const ch = SAME_AS[c] ?? c;
    const code = ch.codePointAt(0)!;
    units += code >= 32 && code < 127 ? table[code - 32]! : (WIDE[ch] ?? table[16]!);
  }
  return (units / 1000) * style.size;
}

const block = (lines: string[], style: TextStyle): Measured => ({
  lines,
  width: Math.max(0, ...lines.map((l) => lineWidth(l, style))),
  height: lines.length * lineHeight(style.size),
  size: style.size,
});

/** Rounding slack when a measured width is compared with the room it was sized for. */
export const SLACK = 1e-6;

/** Greedy word wrap into `maxWidth`; a word wider than that keeps a line of its own. */
export function measure(text: string, style: TextStyle, maxWidth = Infinity): Measured {
  if (hasInline(text, style)) {
    const runs: Run[][] = [];
    for (const para of text.split(/\r?\n/)) {
      let line: Run[] = [];
      for (const word of richWords(para)) {
        const next = line.length ? joinRuns(line, word) : word;
        if (line.length && runsWidth(next, style) > maxWidth + SLACK) {
          runs.push(line);
          line = word;
        } else line = next;
      }
      runs.push(line);
    }
    return {
      lines: runs.map((l) => l.map((r) => r.text).join("")),
      width: Math.max(0, ...runs.map((l) => runsWidth(l, style))),
      height: runs.length * lineHeight(style.size),
      size: style.size,
      runs,
    };
  }
  const lines: string[] = [];
  for (const para of text.split(/\r?\n/)) {
    let line = "";
    for (const word of para.split(BREAK).filter(Boolean)) {
      const next = line ? line + " " + word : word;
      if (line && lineWidth(next, style) > maxWidth + SLACK) {
        lines.push(line);
        line = word;
      } else line = next;
    }
    lines.push(line);
  }
  return block(lines, style);
}

/** The widest word of `text`: no wrap goes narrower. */
export const longestWord = (text: string, style: TextStyle) => measure(text, style, 0).width;

/** The narrowest split of `text` into `n` lines at word breaks (n of 1 or 2). */
export function balanced(text: string, style: TextStyle, n: number): Measured | null {
  const words = text.split(BREAK).filter(Boolean);
  if (n <= 1 || words.length < n) return n <= 1 ? block([words.join(" ")], style) : null;
  let best: Measured | null = null;
  for (let i = 1; i < words.length; i++) {
    const m = block([words.slice(0, i).join(" "), words.slice(i).join(" ")], style);
    if (!best || m.width < best.width) best = m;
  }
  return best;
}

/** Font sizes to try for text set at `size`: the shrink ladder, never under the minimum. */
export const sizesFor = (size: number) => [
  ...new Set(SHRINK.map((k) => Math.max(MIN_FONT, size * k))),
];

/**
 * The shapes a label may take, in preference order: one line, then wrapped, at each step of the shrink ladder.
 * `rank` counts the steps down.
 */
export function labelShapes(text: string, style: TextStyle): (Measured & { rank: number })[] {
  const out: (Measured & { rank: number })[] = [];
  for (const size of sizesFor(style.size))
    for (let n = 1; n <= MAX_LABEL_LINES; n++) {
      const m = balanced(text, { ...style, size }, n);
      if (m) out.push({ ...m, rank: out.length });
    }
  return out;
}

/** Font sizes are searched to this step, in points. */
const SIZE_STEP = 0.5;

/**
 * The largest font size from `size` down to MIN_FONT, on a half-point grid, at which `fits` holds; null when none
 * does. For a block of text set at one size (a table, an agenda), where the shrink ladder is too coarse. `fits` must
 * hold for every size under one that fits.
 */
export function largestSize(size: number, fits: (size: number) => boolean): number | null {
  if (fits(size)) return size;
  let lo = MIN_FONT;
  if (lo >= size || !fits(lo)) return null;
  let hi = size;
  while (hi - lo > SIZE_STEP) {
    const mid = Math.floor((lo + hi) / 2 / SIZE_STEP) * SIZE_STEP;
    if (mid <= lo) break;
    if (fits(mid)) lo = mid;
    else hi = mid;
  }
  return lo;
}

/** The largest step of the shrink ladder at which `text` wraps into `width` with no word broken and at most `maxLines` lines; null when none does. */
export function fit(
  text: string,
  style: TextStyle,
  width: number,
  maxLines = 1,
  height = Infinity,
): Measured | null {
  for (const size of sizesFor(style.size)) {
    const m = measure(text, { ...style, size }, width);
    if (m.width <= width + SLACK && m.lines.length <= maxLines && m.height <= height + SLACK) return m;
  }
  return null;
}
