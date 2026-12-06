import type { PptxComponent } from "@reductoai/pptx/components";
import {
  COLORS,
  EPS,
  LINE_HEIGHT,
  MAX_ROUNDS,
  MIN_FONT,
  OPACITY,
  SLACK,
  SPACE,
  STROKE,
  type BoxedText,
  type Dropped,
  type LegendItem,
  type Mark,
  type Rect,
  type Scene,
  type Stroke,
  type TextStyle,
  type Track,
  balanced,
  boxText,
  boxTexts,
  em,
  fitsTracks,
  frameMark,
  largestSize,
  legend,
  line,
  lineHeight,
  lineWidth,
  longestWord,
  measure,
  offsets,
  rectAt,
  tint,
  tracks,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import type { Slide } from "../chart/native.ts";
import * as z from "zod";
import { UnitFormat } from "./column-state.ts";
import { chartFallback, Datasheet, fmtVal, fontSizeOf } from "./shared.ts";
import { HARVEY_GLYPHS, QUARTERS, type Rating, checkMarks, harveyMarks, ratingMarks, tickMarks } from "./symbol.ts";
import { logoFontSize, logoMarks, logoSize } from "./logo-wall.ts";
import { SpanGroup, filledLabel, chainDepth, chainHeight, chainInset, chainMarks, groupMarks, laneCount, lanesOf, rounded, textOn } from "./chain.ts";

const HARVEY_GLYPH_FILL: Record<string, number> = Object.fromEntries(HARVEY_GLYPHS.map((g, i) => [g, i / QUARTERS]));

/**
 * What a cell shows (its content type); `auto` reads each cell's value. `bullets` is one bullet per line, `rating`
 * a block arrow, `tick` a bare check mark, `logos` a logo placeholder per line, flowing left to right.
 */
export const TableCellKind = z.enum(["text", "number", "harvey", "check", "bar", "bullets", "rating", "tick", "logos", "auto"]);
export type TableCellKind = z.infer<typeof TableCellKind>;

/** A cell's resolved type, after `auto` and per-cell overrides. */
export const CellKind = TableCellKind.exclude(["auto"]);
export type CellKind = z.infer<typeof CellKind>;

/** A rating cell's value, from worst to best: an arrow pointing down, down-right, right, up-right, up. */
export const TableRating = z.enum(["negative", "medium-low", "neutral", "medium-high", "positive"]);
export const RATINGS = TableRating.options;

export const TableColumn = z.strictObject({
  header: z.string(),
  kind: TableCellKind,
  prefix: z.string().optional(),
  suffix: z.string().optional(),
  decimals: z.number().optional(),
  /**
   * A relative width (weights 3 and 1 give a column three times as wide); wins over the width from the content.
   * Once any column has one, a column without one counts as 1. A column never gets narrower than its longest word.
   */
  width: z.number().positive().optional(),
});
export type TableColumn = z.infer<typeof TableColumn>;

export const TableValue = z.union([z.string(), z.number(), z.boolean(), z.null()]);
export type TableValue = z.infer<typeof TableValue>;

/** A header bar over a run of columns, above the column headers; `from` and `to` are column headers. */
export const TableGroup = SpanGroup;
export type TableGroup = SpanGroup;

export const TableState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /**
   * Label font size in points (14 by default), which symbols and bars scale with. `"fit"`
   * takes the largest size at which the table fills its frame with double-spaced rows.
   */
  fontSize: z.union([z.number(), z.literal("fit")]).optional(),
  /** A column whose header is empty joins the header of the column to its left: one bar, rule or chevron over both. */
  columns: z.array(TableColumn),
  /**
   * One entry per row, one value per column. A `harvey` cell takes a whole number of quarters, 0 to 4,
   * or a glyph ○◔◑◕●; a `check` or `tick` cell takes true or false; a `bar` cell takes a number; a `bullets` cell
   * one bullet per line; a `logos` cell one company name per line; a `rating` cell negative, medium-low, neutral, medium-high or positive. `**words**` in
   * text, bullets and row headers are bold.
   */
  rows: z.array(z.array(TableValue)),
  /** Harvey ball fill, tick colour, header rule, row header blocks and group bars. */
  accentColor: z.string(),
  barColor: z.string(),
  /** The first column: plain text, blocks filled with the accent (white bold text), or a light tint of it (bold text). */
  rowHeader: z.enum(["plain", "block", "tint"]).optional(),
  /** Column headers: bold text over a rule, grey bars, or a chain of a pentagon then chevrons after the first column. */
  header: z.enum(["rule", "bar", "chevron"]).optional(),
  /** Header bars over runs of columns. */
  groups: z.array(TableGroup).optional(),
  /** Lines between rows. */
  rules: z.enum(["solid", "dashed", "none"]).optional(),
  /** The rating legend under a table with a rating column (on by default). */
  legend: z.boolean().optional(),
  /** Per-cell number formats that win over the column's, keyed by the exported `cellKey(row label, header)`. */
  cellFormats: z.record(z.string(), UnitFormat).optional(),
  /** Per-cell types that win over the column's, keyed by the exported `cellKey(row label, header)`. */
  cellKinds: z.record(z.string(), CellKind).optional(),
  datasheet: Datasheet.optional(),
});
export type TableState = z.infer<typeof TableState>;

/** Row label (first column) and header, so an override follows its cell when rows move. */
export const cellKey = (row: string, header: string) => `${row}\u0001${header}`;

export const DEFAULT_TABLE: TableState = {
  widthPt: 864,
  heightPt: 392,
  accentColor: "#000000",
  barColor: "#D9D9D9",
  columns: [
    { header: "Player", kind: "text" },
    { header: "Revenue (€m, 2024)", kind: "bar" },
    { header: "Growth", kind: "number", suffix: "%", decimals: 1 },
    { header: "Digital maturity", kind: "auto" },
    { header: "Advisory", kind: "check" },
    { header: "Cloud offering", kind: "check" },
  ],
  rows: [
    ["Allfunds", 612, 8.4, "●", true, true],
    ["Banca Generali", 478, 6.1, "◕", true, false],
    ["Fineco", 401, 11.2, "●", false, true],
    ["Mediolanum", 356, 4.3, "◑", true, false],
    ["Azimut", 289, 3.7, "◑", true, false],
    ["Moltiply", 214, 14.6, "◕", false, true],
    ["Other players", 198, 1.2, "n/a", "☐", "☐"],
  ],
};


export const DEFAULT_TRENDS_TABLE: TableState = {
  widthPt: 864,
  heightPt: 392,
  accentColor: "#000000",
  barColor: "#D9D9D9",
  rowHeader: "block",
  header: "bar",
  rules: "dashed",
  columns: [
    { header: "", kind: "text", width: 1 },
    { header: "Market trends", kind: "bullets", width: 3 },
    { header: "Impact on store operations", kind: "bullets", width: 2 },
    { header: "", kind: "rating", width: 0.5 },
  ],
  rows: [
    [
      "Online grocery",
      "Online share of grocery sales keeps rising, **about 2 points a year** to 2030\nRapid delivery grows fastest in **large cities**",
      "**Back rooms turn into picking hubs** for online orders",
      "medium-low",
    ],
    [
      "Private label",
      "Own brands pass **40% of volume** as shoppers trade down\nPremium own-brand ranges win share from mid-tier brands",
      "**Higher margin per basket**, but more supplier management",
      "positive",
    ],
    [
      "Price sensitivity",
      "Shoppers compare prices across **three or more chains** each month",
      "Promotions lose effect; **everyday low prices** expected",
      "negative",
    ],
    [
      "Fresh and local",
      "Demand for **regional produce** rises in every age group\nShorter supply chains favour stores with own sourcing teams",
      "More **store-level ordering** and waste control",
      "medium-high",
    ],
    [
      "Store automation",
      "Self-checkout and **electronic shelf labels** reach most large stores by 2028",
      "Staff time shifts from tills to **service and replenishment**",
      "positive",
    ],
    [
      "Energy costs",
      "Energy stays at **twice its 2019 level** for refrigeration and lighting",
      "Pressure on **small-format** profitability",
      "neutral",
    ],
  ],
};

export const DEFAULT_TICK_MATRIX: TableState = {
  widthPt: 864,
  heightPt: 392,
  accentColor: "#A61C1C",
  barColor: "#D9D9D9",
  rowHeader: "tint",
  header: "chevron",
  rules: "dashed",
  columns: [
    { header: "Player", kind: "text", width: 2 },
    { header: "First mile", kind: "tick", width: 1 },
    { header: "Linehaul", kind: "tick", width: 1 },
    { header: "Cross-dock", kind: "tick", width: 1 },
    { header: "Warehousing", kind: "tick", width: 1 },
    { header: "Last mile", kind: "tick", width: 1 },
    { header: "Returns", kind: "tick", width: 1 },
    { header: "Customs", kind: "tick", width: 1 },
  ],
  groups: [
    { label: "Network services", from: "First mile", to: "Cross-dock" },
    { label: "Contract logistics", from: "Warehousing", to: "Customs" },
  ],
  rows: [
    ["Harbourline Logistics", true, true, true, true, true, true, true],
    ["Nordvik Freight", true, true, true, false, false, false, true],
    ["Cobalt Parcel", false, false, true, false, true, true, false],
    ["Tern Supply Chain", false, false, false, true, true, true, false],
    ["Meridian 3PL", false, true, false, true, false, true, true],
    ["Regional hauliers", true, true, false, false, true, false, false],
  ],
};

const isNum = (v: TableValue): v is number => typeof v === "number" && Number.isFinite(v);


export const isHarveyGlyph = (v: TableValue) => typeof v === "string" && v.trim() in HARVEY_GLYPH_FILL;

/** A glyph ○◔◑◕●, a whole number of quarters 0..4, or a fractional 0..1 share. */
export function harveyFraction(v: TableValue): number {
  if (typeof v === "string") return HARVEY_GLYPH_FILL[v.trim()] ?? 0;
  if (!isNum(v)) return 0;
  return Math.max(0, Math.min(1, Number.isInteger(v) ? v / QUARTERS : v));
}

const CHECK_YES = new Set(["true", "yes", "y", "v", "✓", "✔", "☑"]);
const CHECK_NO = new Set(["false", "no", "n", "x", "✗", "✘", "☒"]);
const CHECK_EMPTY = new Set(["☐", "□"]);
const CHECK_CODES: Record<string, boolean | null> = { "0": null, "1": true, "2": false };

const checkWord = (v: TableValue) =>
  String(v ?? "")
    .trim()
    .toLowerCase();

/** A checkbox word or mark; the codes 0, 1 and 2 count only in a checkbox column. */
export const isCheckValue = (v: TableValue) =>
  typeof v === "boolean" ||
  (typeof v === "string" &&
    (CHECK_YES.has(checkWord(v)) || CHECK_NO.has(checkWord(v)) || CHECK_EMPTY.has(v.trim())));

/** A checkbox state as 1, 2 and 0: true is a tick, false a cross, null an empty box. */
export function checkState(v: TableValue): boolean | null {
  if (typeof v === "boolean") return v;
  const t = checkWord(v);
  if (t in CHECK_CODES) return CHECK_CODES[t]!;
  if (CHECK_YES.has(t)) return true;
  if (CHECK_NO.has(t)) return false;
  return null;
}

/** A rating word: negative, medium-low, neutral, medium-high or positive (any case, a space for the hyphen); null otherwise. */
export function ratingOf(v: TableValue): Rating | null {
  const t = checkWord(v).replace(/\s+/g, "-");
  return (RATINGS as readonly string[]).includes(t) ? (t as Rating) : null;
}

/** A bullets cell's items: one per line, any typed bullet dropped. */
export const bulletItems = (v: TableValue) =>
  String(v ?? "")
    .split(/\r?\n/)
    .map((l) => l.trim().replace(/^[•▪\-–]\s+/, ""))
    .filter(Boolean);

/** A logos cell's names: one per line. */
export const logoNames = (v: TableValue) =>
  String(v ?? "")
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

/** What an `auto` cell shows, from its value. */
export function autoKind(v: TableValue): CellKind {
  if (isHarveyGlyph(v)) return "harvey";
  if (isCheckValue(v)) return "check";
  return isNum(v) ? "number" : "text";
}

/** A cell's type: its override, else its column's, with `auto` read from the value. */
export function resolveKind(state: TableState, ri: number, ci: number): CellKind {
  const col = state.columns[ci]!;
  const row = state.rows[ri] ?? [];
  const kind = state.cellKinds?.[cellKey(String(row[0] ?? ""), col.header)] ?? col.kind;
  return kind === "auto" ? autoKind(row[ci] ?? null) : kind;
}

/** A cell's column with the cell's own number format laid over it. */
function cellColumn(state: TableState, ri: number, ci: number): TableColumn {
  const col = state.columns[ci]!;
  const own = state.cellFormats?.[cellKey(String(state.rows[ri]?.[0] ?? ""), col.header)];
  return own ? { ...col, ...own } : col;
}

/** Sets one cell's value; null empties it. */
export function setTableCell(state: TableState, ri: number, ci: number, v: TableValue): TableState {
  const rows = state.rows.map((r, i) => (i === ri ? r.map((x, j) => (j === ci ? v : x)) : r));
  return { ...state, rows };
}

function cellText(col: TableColumn, v: TableValue, kind: TableCellKind = col.kind): string {
  if (v == null || v === "") return "";
  if (kind === "number" || kind === "bar") {
    return isNum(v) ? fmtVal(v, col.prefix ?? "", col.suffix ?? "", col.decimals) : String(v);
  }
  return String(v);
}

type Cell = { kind: CellKind; v: TableValue; text: string; items: string[] };

const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);
const isSymbol = (k: CellKind) => k === "harvey" || k === "check" || k === "rating" || k === "tick";
const RATING_LABEL: Record<Rating, string> = {
  negative: "Negative",
  "medium-low": "Medium-low",
  neutral: "Neutral",
  "medium-high": "Medium-high",
  positive: "Positive",
};

/** The rating legend: an arrow and a name per rating, in one row (or more when the frame is narrow). */
const ratingLegend = (fs: number, width: number) =>
  legend(
    RATINGS.map((r): LegendItem => ({ text: RATING_LABEL[r], color: COLORS.ink, swatch: "square", draw: (c, d) => ratingMarks(c, d, r, `legend:${r}`) })),
    fs,
    width,
    true,
  );

/**
 * Each column's width: from its content, or, once any column has a `width` (the others then count as 1), its share
 * by weight of the room; a column too narrow for its longest word keeps that width and the rest share the remainder.
 */
function columnWidths(state: TableState, cols: Track[], room: number): number[] {
  if (!state.columns.some((c) => c.width) || !fitsTracks(cols, room)) return tracks(cols, room);
  const weights = state.columns.map((c) => c.width ?? 1);
  const open = new Set(weights.map((_, i) => i));
  const out = cols.map(() => 0);
  let left = room;
  for (let changed = true; changed; ) {
    changed = false;
    const total = sum([...open].map((i) => weights[i]!));
    for (const i of open)
      if ((left * weights[i]!) / total < cols[i]!.min) {
        out[i] = cols[i]!.min;
        left -= cols[i]!.min;
        open.delete(i);
        changed = true;
      }
    if (!changed) for (const i of open) out[i] = (left * weights[i]!) / total;
  }
  return out;
}

/** A run of columns under one header: `a` to `b`, the columns after `a` having empty headers. */
type HeaderRun = { a: number; b: number; label: string };

/**
 * The column headers as runs: a column whose header is empty joins the run to its left. The first column starts a
 * run, and so does the second under a chevron header, since the chain starts there.
 */
export function headerRuns(state: TableState): HeaderRun[] {
  const chevron = (state.header ?? "rule") === "chevron";
  const runs: HeaderRun[] = [];
  state.columns.forEach((c, ci) => {
    const last = runs.at(-1);
    if (last && !c.header.trim() && !(chevron && ci === 1)) last.b = ci;
    else runs.push({ a: ci, b: ci, label: c.header });
  });
  return runs;
}

/** A symbol's side in a cell: a rating arrow one and a half line heights, a tick one line height, others one em. */
const symbolSide = (kind: CellKind, fs: number) => em(fs, kind === "rating" ? SPACE.rating : kind === "tick" ? SPACE.tickMark : SPACE.symbol);

/**
 * Columns sized from their content (a column never breaks a word; spare width goes to bar columns, or to every
 * column when there are none, or to the columns with a `width`), group bars and the header over the rows, rows as tall
 * as their content plus `rowPad` em above and below and stretched to fill the frame, the rating legend under them.
 */
function tableLayout(state: TableState, cells: Cell[][], fs: number, rowPad: number = SPACE.pad) {
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const sym = em(fs, SPACE.symbol);
  const indent = em(fs, SPACE.bullet);
  const header = state.header ?? "rule";
  const rowHeader = state.rowHeader ?? "plain";
  const chevron = header === "chevron";
  const head = { size: fs, bold: true };
  const style = (ci: number): TextStyle => ({ size: fs, inline: true, bold: ci === 0 && rowHeader !== "plain" });
  // Bars, chevrons and blocks stand apart; a rule header runs the columns together.
  const colGap = header !== "rule" || rowHeader === "block" ? gap : 0;
  const isBar = state.columns.map((_, ci) => cells.some((r) => r[ci]!.kind === "bar"));
  const anyBar = isBar.includes(true);
  // Logo placeholders: one size for the table, a gap apart, as many to a row as the cell holds.
  const logo = logoSize(fs);
  const logoRow = (k: number) => (k > 0 ? k * logo.w + (k - 1) * gap : 0);
  const extents = state.columns.map((_, ci) =>
    cells.map((r): [number, number] => {
      const c = r[ci]!;
      if (isSymbol(c.kind)) return [symbolSide(c.kind, fs), symbolSide(c.kind, fs)];
      if (c.kind === "text") return [longestWord(c.text, style(ci)), lineWidth(c.text, style(ci))];
      if (c.kind === "logos") return [logo.w, logoRow(c.items.length)];
      if (c.kind === "bullets")
        return [indent + Math.max(0, ...c.items.map((t) => longestWord(t, style(ci)))), indent + Math.max(0, ...c.items.map((t) => lineWidth(t, style(ci))))];
      const w = lineWidth(c.text, style(ci)) + (c.kind === "bar" ? pad + sym : 0);
      return [w, w];
    }),
  );
  // A chevron's point takes a share of its height, so the header's height and the widths are solved together.
  let [depth, stepH] = [0, 0];
  let widths: number[] = [];
  let cols: Track[] = [];
  let xs: number[] = [];
  const runs = headerRuns(state);
  const chainRuns = chevron ? runs.filter((r) => r.a > 0) : [];
  const spanW = (r: HeaderRun) => xs[r.b]! + widths[r.b]! - xs[r.a]!;
  const room = () => state.widthPt - (state.columns.length - 1) * colGap - (chevron ? depth : 0);
  for (let round = 0; round < MAX_ROUNDS; round++) {
    cols = state.columns.map((_, ci) => {
      // A run's header asks its first column for the room; the columns it joins ask for none.
      const run = runs.find((r) => r.a === ci);
      const label = run?.label ?? "";
      const k = chainRuns.findIndex((r) => r.a === ci);
      const inset = k >= 0 ? chainInset(k, depth, pad, 0) + pad : 2 * pad;
      const hmin = label.trim() ? longestWord(label, head) + inset : 0;
      const hwant = label.trim() ? (balanced(label, head, 2)?.width ?? lineWidth(label, head)) + inset : 0;
      const min = Math.max(hmin, ...extents[ci]!.map((e) => e[0] + 2 * pad));
      const want = Math.max(min, hwant, ...extents[ci]!.map((e) => e[1] + 2 * pad));
      return { min, want, grow: !anyBar || isBar[ci] ? 1 : 0 };
    });
    widths = columnWidths(state, cols, room());
    xs = offsets(widths, 0, colGap);
    if (!chevron) break;
    const h = chainHeight(chainRuns.map((r) => r.label), { xs: [], cols: chainRuns.map(spanW), fs, pad }, depth, 0);
    if (h <= stepH + EPS) break;
    stepH = h;
    depth = chainDepth(h);
  }
  const inner = (ci: number) => Math.max(0, widths[ci]! - 2 * pad);
  const logosPerRow = (ci: number) => Math.max(1, Math.floor((inner(ci) + gap) / (logo.w + gap) + SLACK));
  const logosHeight = (n: number, ci: number) => {
    const k = Math.ceil(n / logosPerRow(ci));
    return k > 0 ? k * logo.h + (k - 1) * gap : 0;
  };
  const lanes = lanesOf(
    state.columns.map((c) => c.header),
    state.groups ?? [],
  );
  const laneH = lineHeight(fs) + 2 * pad;
  const headTop = laneCount(lanes) * (laneH + gap);
  const headText = Math.max(0, ...runs.map((r) => (chevron && r.a > 0 ? 0 : measure(r.label, head, Math.max(0, spanW(r) - 2 * pad)).height)));
  const headerH = header === "rule" ? headText + pad : Math.max(stepH, headText + 2 * pad);
  const rowsTop = headTop + headerH + (header === "rule" ? 0 : gap);
  const bulletsHeight = (items: string[], ci: number) =>
    sum(items.map((t) => measure(t, style(ci), inner(ci) - indent).height)) + Math.max(0, items.length - 1) * pad;
  // Blocks and tints stand a gap apart, inside their rows.
  const apart = rowHeader === "plain" ? 0 : gap;
  const rows: Track[] = cells.map((r) => {
    const h = Math.max(
      lineHeight(fs),
      ...r.map((c, ci) =>
        isSymbol(c.kind) ? symbolSide(c.kind, fs) : c.kind === "text" ? measure(c.text, style(ci), inner(ci)).height : c.kind === "bullets" ? bulletsHeight(c.items, ci) : c.kind === "logos" ? logosHeight(c.items.length, ci) : 0,
      ),
    );
    const row = h + 2 * em(fs, rowPad) + apart;
    return { min: row, want: row, grow: 1 };
  });
  const rated = state.legend !== false && cells.some((r) => r.some((c) => c.kind === "rating"));
  const key = rated ? ratingLegend(fs, state.widthPt) : null;
  const legendH = key ? key.height + gap : 0;
  const roomH = state.heightPt - rowsTop - legendH;
  const fits = fitsTracks(cols, room()) && sum(rows.map((r) => r.min)) <= roomH && (!key || key.width <= state.widthPt + EPS);
  // Rows too tall for the frame even at the smallest size keep their height; those past the frame are left out.
  let kept = rows.length;
  while (kept > 0 && sum(rows.slice(0, kept).map((r) => r.min)) > roomH + EPS) kept--;
  const heights = [...tracks(rows.slice(0, kept), Math.max(0, roomH)), ...rows.slice(kept).map((r) => r.min)];
  return { bottom: state.heightPt - legendH, fs, pad, gap, sym, indent, logo, logosPerRow, logosHeight, style, header, rowHeader, apart, xs, widths, runs, chainRuns, spanW, depth, lanes, laneH, headTop, headerH, tops: offsets(heights, rowsTop), heights, isBar, key, fits };
}

/** Builds each cell from its value and type. */
function tableCells(state: TableState): Cell[][] {
  return state.rows.map((row, ri) =>
    state.columns.map((_, ci): Cell => {
      const kind = resolveKind(state, ri, ci);
      const v = row[ci] ?? null;
      return { kind, v, text: cellText(cellColumn(state, ri, ci), v, kind), items: kind === "bullets" ? bulletItems(v) : kind === "logos" ? logoNames(v) : [] };
    }),
  );
}

/**
 * A table as a scene: auto-sized text and bullet cells, Harvey balls, checkboxes, ticks, rating arrows and inline
 * bars, under a ruled, barred or chevron header and optional group bars.
 */
export function tableScene(state: TableState): Scene {
  const W = state.widthPt;
  const H = state.heightPt;
  const cells = tableCells(state);
  const { fontSize } = state;
  // A row is at least one line tall, so no size above this one fits.
  const want = fontSize === "fit" ? H / (cells.length + 1) / LINE_HEIGHT : fontSizeOf({ fontSize });
  const fs =
    (fontSize === "fit" ? largestSize(want, (s) => tableLayout(state, cells, s, SPACE.rowAir).fits) : null) ??
    largestSize(want, (s) => tableLayout(state, cells, s).fits) ??
    MIN_FONT;
  const g = tableLayout(state, cells, fs);
  const marks: Mark[] = [frameMark(W, H)];
  const dropped: Dropped[] = [];
  const boxed: BoxedText[] = [];
  const text = (t: string, style: TextStyle, box: Rect, ax: number, ay: number, role: string, key: string, color: string = COLORS.ink) => {
    if (!t) return;
    const r = boxText(t, { ...style, color }, box, ax, ay, role, key);
    if ("mark" in r) marks.push(r.mark);
    else dropped.push(r.dropped);
  };
  const filled = ({ mark, text: t }: { mark: Mark; text: BoxedText }) => {
    marks.push(mark);
    text(t.text, t.style, t.box, t.ax, t.ay, t.role, t.key ?? "", t.style.color);
  };
  const ALIGN = { left: 0, center: 0.5, right: 1 } as const;
  const columns = { xs: g.xs, cols: g.widths, fs, pad: g.pad };
  const inkBox = (r: Rect) => rectAt(r.left + g.pad, r.top + g.pad, Math.max(0, r.width - 2 * g.pad), Math.max(0, r.height - 2 * g.pad));
  const blockFill = g.rowHeader === "block" ? state.accentColor : tint(state.accentColor, OPACITY.tint);

  const groups = groupMarks(g.lanes, columns, 0, g.laneH, g.gap, state.accentColor);
  marks.push(...groups.marks);
  boxed.push(...groups.texts);

  // Headers: the chain takes every column after the first; bars and the first column's header sit in their own box.
  if (g.chainRuns.length) {
    const chain = chainMarks(
      g.chainRuns.map((r) => ({ label: r.label, fill: state.accentColor, outline: false })),
      { ...columns, xs: g.chainRuns.map((r) => g.xs[r.a]!), cols: g.chainRuns.map(g.spanW) },
      g.headTop,
      g.headerH,
      g.depth,
      0,
    );
    marks.push(...chain.marks);
    boxed.push(...chain.texts);
  }
  g.runs.forEach((run) => {
    const ci = run.a;
    if (g.header === "chevron" && ci > 0) return;
    const rect = rectAt(g.xs[ci]!, g.headTop, g.spanW(run), g.headerH);
    const key = `header:${ci}`;
    if (g.header === "rule") {
      const align = ci === 0 ? "left" : state.columns[ci]!.kind === "number" && run.b === ci ? "right" : "center";
      const box = rectAt(rect.left + g.pad, rect.top, Math.max(0, rect.width - 2 * g.pad), rect.height - g.pad);
      text(run.label, { size: fs, bold: true, align }, box, ALIGN[align], 1, "header", key);
      return;
    }
    if (!run.label.trim()) return;
    // A first column of blocks or tints heads with its own fill; bars are grey.
    const fill = ci === 0 && g.rowHeader !== "plain" ? blockFill : g.header === "bar" ? COLORS.muted : null;
    if (fill) filled(filledLabel(rect, run.label, { size: fs }, fill, g.pad, "header", key));
    else text(run.label, { size: fs, bold: true, align: "left" }, inkBox(rect), 0, 1, "header", key);
  });
  if (g.header === "rule") {
    const y = g.headTop + g.headerH;
    marks.push(line({ x: 0, y }, { x: W, y }, "rule", { color: state.accentColor, weight: STROKE.axis }));
  }

  // Bar columns share one scale per column: negative values hang left of a zero line, every value reads right of its bar.
  const bars = state.columns.map((_, ci) => {
    if (!g.isBar[ci]) return null;
    const vals = cells.map((r) => r[ci]!).filter((c) => c.kind === "bar");
    const nums = vals.map((c) => (isNum(c.v) ? c.v : 0));
    const labelW = Math.max(0, ...vals.map((c) => lineWidth(c.text, { size: fs })));
    const neg = Math.max(0, ...nums.map((v) => -v));
    // A pad either side of the column and one between a bar and its value.
    const span = Math.max(0, g.widths[ci]! - 2 * g.pad - g.pad - labelW);
    const range = Math.max(0, ...nums) + neg;
    const unit = range > 0 ? span / range : 0;
    return { labelW, unit, zero: g.xs[ci]! + g.pad + neg * unit };
  });

  // A logos column's names share one size: the largest at which each fits its placeholder.
  const logoFs = state.columns.map((_, ci) => {
    const names = cells.flatMap((r) => (r[ci]!.kind === "logos" ? r[ci]!.items : []));
    return names.length ? logoFontSize(names.map((name) => ({ name, bold: false })), g.logo.w, g.logo.h, fs) : fs;
  });

  const rules = state.rules ?? "solid";
  const ruleX = g.rowHeader === "block" ? (g.xs[1] ?? 0) : 0;
  cells.forEach((row, ri) => {
    if (g.tops[ri]! + g.heights[ri]! > g.bottom + EPS) {
      dropped.push({ text: String(state.rows[ri]?.[0] ?? ""), box: rectAt(0, g.tops[ri]!, W, g.heights[ri]!), reason: "no room for the row in the frame" });
      return;
    }
    // The row's own band: blocks and tints keep half a gap above and below.
    const top = g.tops[ri]! + g.apart / 2;
    const h = g.heights[ri]! - g.apart;
    row.forEach((c, ci) => {
      const key = `cell:${ri}:${ci}`;
      // Under a chevron, a cell centres on the chevron, which reaches half its point further right.
      const x = g.xs[ci]! + (g.header === "chevron" && ci > 0 ? g.depth / 2 : 0);
      const w = g.widths[ci]!;
      const centre = { x: x + w / 2, y: top + h / 2 };
      const d = Math.max(0, Math.min(symbolSide(c.kind, fs), h - 2 * g.pad, w - 2 * g.pad));
      const style = g.style(ci);
      if (ci === 0 && g.rowHeader !== "plain") {
        filled(filledLabel(rectAt(x, top, w, h), c.text, style, blockFill, g.pad, "row-header", key));
      } else if (c.kind === "harvey") {
        if (c.v != null && c.v !== "") marks.push(...harveyMarks(centre, d, harveyFraction(c.v), state.accentColor, key));
      } else if (c.kind === "check") marks.push(...checkMarks(centre, d, checkState(c.v), COLORS.ink, key));
      else if (c.kind === "tick") {
        if (checkState(c.v) === true) marks.push(...tickMarks(centre, d, state.accentColor, key));
      } else if (c.kind === "rating") {
        const r = ratingOf(c.v);
        if (r) marks.push(...ratingMarks(centre, d, r, key));
      } else if (c.kind === "bullets") {
        const iw = Math.max(0, w - 2 * g.pad - g.indent);
        const ms = c.items.map((t) => measure(t, style, iw));
        let y = top + (h - sum(ms.map((m) => m.height)) - Math.max(0, ms.length - 1) * g.pad) / 2;
        ms.forEach((m, i) => {
          text("•", { size: fs, align: "left" }, rectAt(x + g.pad, y, g.indent, lineHeight(fs)), 0, 0, "bullet", `${key}:${i}`);
          text(c.items[i]!, { ...style, align: "left" }, rectAt(x + g.pad + g.indent, y, iw, m.height), 0, 0, "cell", `${key}:${i}`);
          y += m.height + g.pad;
        });
      } else if (c.kind === "logos") {
        const k = g.logosPerRow(ci);
        const y0 = top + (h - g.logosHeight(c.items.length, ci)) / 2;
        c.items.forEach((name, i) => {
          const rect = rectAt(x + g.pad + (i % k) * (g.logo.w + g.gap), y0 + Math.floor(i / k) * (g.logo.h + g.gap), g.logo.w, g.logo.h);
          const p = logoMarks(name, rect, logoFs[ci]!, null, `${key}:${i}`);
          marks.push(p.mark);
          text(name, p.text.style, p.text.box, 0.5, 0.5, `logo-name:${ci}`, p.text.key!);
        });
      } else if (c.kind === "bar" && bars[ci]) {
        const b = bars[ci]!;
        const len = isNum(c.v) ? Math.abs(c.v) * b.unit : 0;
        const x0 = isNum(c.v) && c.v < 0 ? b.zero - len : b.zero;
        const thick = Math.min(em(fs, SPACE.swatch), h - 2 * g.pad);
        if (len > 0)
          marks.push({ kind: "rect", role: "bar", key, rect: rectAt(x0, centre.y - thick / 2, len, thick), fill: state.barColor, stroke: { color: COLORS.ink, weight: STROKE.grid } });
        const lx = Math.max(b.zero, x0 + len) + (len > 0 ? g.pad : 0);
        text(c.text, { size: fs, align: "left" }, rectAt(lx, top, b.labelW, h), 0, 0.5, "cell", key);
      } else {
        const col = state.columns[ci]!;
        const align = c.kind === "number" && col.kind !== "auto" ? "right" : ci === 0 ? "left" : "center";
        text(c.text, { ...style, align }, rectAt(x + g.pad, top, Math.max(0, w - 2 * g.pad), h), ALIGN[align], 0.5, "cell", key);
      }
    });
    const y = g.tops[ri]! + g.heights[ri]!;
    const last = ri === cells.length - 1 || g.tops[ri + 1]! + g.heights[ri + 1]! > g.bottom + EPS;
    const stroke: Stroke | null =
      rules === "none" ? null
      : rules === "dashed" ? (last ? null : { color: COLORS.muted, weight: STROKE.grid, dash: "dash" })
      : last ? { color: COLORS.ink, weight: STROKE.axis }
      : { color: COLORS.hairline, weight: STROKE.grid };
    if (stroke) marks.push(line({ x: ruleX, y }, { x: W, y }, "rule", stroke));
  });

  if (g.key) marks.push(...g.key.marks({ x: W - g.key.width, y: H - g.key.height }));
  const set = boxTexts(boxed);
  return { width: W, height: H, marks: [...marks, ...set.marks], dropped: [...dropped, ...set.dropped] };
}

export function renderTable(slide: Slide, state: TableState): void {
  emit(tableScene(state), slide);
}

export const tableComponent: PptxComponent<TableState> = {
  type: "reducto.table",
  fallback: (state) => chartFallback(state, (slide) => renderTable(slide, state)),
};
