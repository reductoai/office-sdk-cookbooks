import * as z from "zod";
import { groupFallback, type ComponentFallback } from "@reductoai/pptx/components";
import type { Slide } from "@reductoai/pptx/officejs";
import type { Pt } from "../chart/geom.ts";
import { dateFormat, numberFormat, numberSymbols } from "../chart/intl.ts";

/** The default label size, 14pt. */
export const DEFAULT_FONT_SIZE = 14;

/** A chart's label size, from its fontSize setting. */
export const fontSizeOf = (state: { fontSize?: number }) => state.fontSize ?? DEFAULT_FONT_SIZE;

/** The block the chart reads, 0-based and inclusive, with its header in row `r1`. */
export const SheetRange = z.strictObject({
  sheet: z.number(),
  r1: z.number(),
  c1: z.number(),
  r2: z.number(),
  c2: z.number(),
});
export type SheetRange = z.infer<typeof SheetRange>;

/** The chart's block in its workbook; `id` names a copy in browser storage from before decks carried the workbook. */
export const Datasheet = z.strictObject({ id: z.string().optional(), range: SheetRange });
export type Datasheet = z.infer<typeof Datasheet>;

/** A series of a chart that only names and colours its series. */
export const NamedSeries = z.strictObject({ name: z.string().regex(/\S/), color: z.string() });
export type NamedSeries = z.infer<typeof NamedSeries>;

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

/** Fields every chart state takes besides its own. */
export const ChartCommon = z.strictObject({
  /**
   * The BCP 47 locale of every number and date the chart prints, such as "en-GB", "de-DE" or "fr-FR". Numbers take
   * its decimal mark and thousands grouping ("1,234.5" in en-US, "1.234,5" in de-DE, "1 234,5" in fr-FR) around the
   * chart's own prefix and suffix; dates, a Gantt's milestone, bar, today and date line captions, show the day and
   * abbreviated month name ("1 Mar" in en-GB, "Mar 1" in en-US, with the year only when the timeline spans more
   * than one) and its calendar's month names. Default "en-US".
   */
  locale: z.string().optional(),
  /** Group thousands as the locale does ("12,345"); false prints "12345". Default true. */
  grouping: z.boolean().optional(),
});
export type ChartCommon = z.infer<typeof ChartCommon>;

/** How a chart prints its numbers: its locale and whether thousands are grouped. */
export type NumberStyle = Pick<ChartCommon, "locale" | "grouping">;

// Set only for the span of one synchronous render, so two charts never share it.
let numberStyle: NumberStyle = {};

/** Runs a synchronous render with the chart's locale and grouping for every number it prints or reads. */
export function withNumberStyle<T>(style: NumberStyle | undefined, run: () => T): T {
  const prev = numberStyle;
  numberStyle = { locale: style?.locale, grouping: style?.grouping };
  try {
    return run();
  } finally {
    numberStyle = prev;
  }
}

/** A chart's group fallback, drawn in the chart's own locale. */
export function chartFallback<S extends object>(
  state: S,
  build: (slide: Slide) => void,
): Promise<ComponentFallback> {
  return groupFallback((slide) => withNumberStyle(state as NumberStyle, () => build(slide)));
}

// The narrow no-break and thin spaces some locales group digits with (fr-FR, sv-SE). The slide fonts have no glyph
// for them, so a viewer draws a missing-glyph box; the plain no-break space is in every font.
const UNDRAWN_SPACES = /[\u202f\u2009]/g;

/** A non-negative number's digits in the chart's locale, with exactly `decimals` fraction digits. */
function digits(abs: number, decimals: number): string {
  const text = numberFormat(numberStyle.locale, decimals, numberStyle.grouping ?? true).format(abs);
  return text.replace(UNDRAWN_SPACES, "\u00a0");
}

/** The chart locale's minus sign. */
const minus = () => numberSymbols(numberStyle.locale).minus;

/** Reads a printed number back, whatever its prefix and suffix, with the separators of the chart's locale. */
export function parseShown(text: string): number {
  const { decimal, group, minus: neg, digits: ds } = numberSymbols(numberStyle.locale);
  let s = "";
  for (const ch of text) {
    const d = ds.indexOf(ch);
    s += d >= 0 ? String(d) : ch === decimal ? "." : ch === neg || ch === "-" ? "-" : ch === group ? "" : ch >= "0" && ch <= "9" ? ch : "";
  }
  return Number(s);
}

export function fmtVal(n: number, prefix = "", suffix = "", decimals?: number): string {
  const sign = n < 0 ? minus() : "";
  const abs = Math.abs(n);
  const d = decimals ?? (Number.isInteger(abs) ? 0 : 1);
  return `${sign}${prefix}${digits(abs, d)}${suffix}`;
}

/** The default number format: as many decimals as the most precise datasheet cell, at most 2. */
export function dataDecimals(values: Iterable<number | null | undefined>): number {
  let d = 0;
  for (const v of values) {
    if (typeof v !== "number" || !Number.isFinite(v)) continue;
    while (d < 2 && Math.abs(v * 10 ** d - Math.round(v * 10 ** d)) > 1e-6) d++;
  }
  return d;
}

const MONTHS = Array.from({ length: 12 }, (_, m) =>
  dateFormat("en-US", { month: "long" }).format(Date.UTC(2000, m, 1)).toLowerCase(),
);
const YEAR = "(?:FY|CY)?\\s*'?(\\d{4}|\\d{2})";
const SEP = "[\\s\\-/'.]*";
const MONTH_NAME = "([a-z]{3,})\\.?";
const fullYear = (y: string) => (y.length === 2 ? 2000 + Number(y) : Number(y));
/** A month's index from its name or an abbreviation of at least three letters (Mar, Sept), else -1. */
const monthOf = (name: string) => MONTHS.findIndex((m) => m.startsWith(name.toLowerCase()));

/**
 * A category label read as a period: its first month (months since year 0) when it names a year, half, quarter or
 * month of a year (2024, FY24, 2030E, H1 2024, Q1-24, 1Q24, 2024Q1, Jan-24, January 2024, 2024-01), or no month but
 * its length when it names a half, quarter or month without a year (Q3, H1, Mar). Null when it is no period.
 */
export function periodOf(label: string): { month: number | null; length: number } | null {
  const l = label.trim();
  // An estimate or forecast mark may follow: 2030E, 2025F, 2024 (A).
  const m = (re: string) => new RegExp("^" + re + "\\s*(?:[A-Z]|\\([A-Z]\\))?$", "i").exec(l);
  let r = m("(?:FY|CY)?\\s*(\\d{4})") ?? m("(?:FY|CY)\\s*'?(\\d{2})");
  if (r) return { month: fullYear(r[1]!) * 12, length: 12 };
  for (const [letter, length] of [["Q", 3], ["H", 6]] as const) {
    const n = "([1-" + 12 / length + "])";
    r = m(letter + n + SEP + YEAR) ?? m(n + letter + SEP + YEAR);
    if (r) return { month: fullYear(r[2]!) * 12 + (Number(r[1]) - 1) * length, length };
    r = m("(?:FY|CY)?(\\d{4})" + SEP + letter + n);
    if (r) return { month: Number(r[1]) * 12 + (Number(r[2]) - 1) * length, length };
    if (m(letter + n) ?? m(n + letter)) return { month: null, length };
  }
  r = m(MONTH_NAME + SEP + YEAR);
  if (r && monthOf(r[1]!) >= 0) return { month: fullYear(r[2]!) * 12 + monthOf(r[1]!), length: 1 };
  r = m("(\\d{4})[-/.](\\d{1,2})");
  if (r && Number(r[2]) >= 1 && Number(r[2]) <= 12) return { month: Number(r[1]) * 12 + Number(r[2]) - 1, length: 1 };
  r = m("(\\d{1,2})[-/.](\\d{4})");
  if (r && Number(r[1]) >= 1 && Number(r[1]) <= 12) return { month: Number(r[2]) * 12 + Number(r[1]) - 1, length: 1 };
  r = m(MONTH_NAME);
  return r && monthOf(r[1]!) >= 0 ? { month: null, length: 1 } : null;
}

/**
 * The span a CAGR compounds over: in years (annual) when the caller gives the years, or when both category labels are
 * periods (periodOf; periods without a year count one period per category step), else category steps, not years.
 */
export function cagrSpan(fromLabel: string, toLabel: string, steps: number, years?: number): { periods: number; annual: boolean } {
  if (years !== undefined && years > 0) return { periods: years, annual: true };
  const [a, b] = [periodOf(fromLabel), periodOf(toLabel)];
  if (a?.month != null && b?.month != null && a.month !== b.month) return { periods: Math.abs(b.month - a.month) / 12, annual: true };
  if (a && b && a.month === null && b.month === null && a.length === b.length) return { periods: (steps * a.length) / 12, annual: true };
  return { periods: steps, annual: false };
}

/** A CAGR arrow's growth from v0 to v1 `steps` categories apart, per year where `cagrSpan` finds years; null unless both are positive. */
export function cagrOf(v0: number, v1: number, spec: { from: string; to: string; years?: number }, steps: number): { rate: number; annual: boolean } | null {
  if (!(v0 > 0 && v1 > 0)) return null;
  const { periods, annual } = cagrSpan(spec.from, spec.to, steps, spec.years);
  return { rate: (v1 / v0) ** (1 / periods) - 1, annual };
}

/** A CAGR arrow's text: the compound rate per year ("+28% p.a."), or per category step when its span is not in years. */
export function cagrText(g: { rate: number; annual: boolean }): string {
  return fmtSignedPct(g.rate, 0) + (g.annual ? " p.a." : " per period");
}

export function fmtSignedPct(ratio: number, decimals = 1): string {
  const pct = ratio * 100;
  const sign = pct > 0 ? "+" : pct < 0 ? minus() : "";
  return `${sign}${digits(Math.abs(pct), decimals)}%`;
}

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

