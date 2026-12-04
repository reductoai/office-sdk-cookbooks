import type { PptxComponent } from "@reductoai/pptx/components";
import type { Slide } from "./native-chart.ts";
import { addCheckbox, addHarveyBall } from "./primitives.ts";
import {
  chartFallback,
  type Datasheet,
  addLabel,
  fitText,
  fmtVal,
  fontSizeOf,
  textWidth,
  wrapLines,
} from "./shared.ts";

/** What a cell shows, as think-cell's "cell content type"; `auto` reads each cell's value. */
export type TableCellKind = "text" | "number" | "harvey" | "check" | "bar" | "auto";

/** A cell's resolved type, after `auto` and per-cell overrides. */
export type CellKind = Exclude<TableCellKind, "auto">;

export type TableColumn = {
  header: string;
  kind: TableCellKind;
  prefix?: string;
  suffix?: string;
  decimals?: number;
};

export type TableValue = string | number | boolean | null;

export type TableState = {
  widthPt: number;
  heightPt: number;
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  columns: TableColumn[];
  /** One entry per row, one value per column. */
  rows: TableValue[][];
  /** Harvey ball fill and header rule. */
  accentColor: string;
  barColor: string;
  /** Per-cell types that win over the column's, keyed by `cellKey(row label, header)`. */
  cellKinds?: Record<string, CellKind>;
  datasheet?: Datasheet;
};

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

const INK = "#000000";
const HAIR = "#BFBFBF";
const PAD = 6;
const CHAR_W = 0.52;
const FIXED_W = { harvey: 64, check: 64 } as const;

type Grid = {
  x: number[];
  w: number[];
  headerH: number;
  rowH: number;
  fs: number;
  barMax: number[];
  /** The largest negative magnitude per bar column; its bars hang left of a zero line. */
  barNeg: number[];
  /** One size for every header name. */
  headerFs: number;
};

const isNum = (v: TableValue): v is number => typeof v === "number" && Number.isFinite(v);

const HARVEY_GLYPHS: Record<string, number> = { "○": 0, "◔": 0.25, "◑": 0.5, "◕": 0.75, "●": 1 };

export const isHarveyGlyph = (v: TableValue) => typeof v === "string" && v.trim() in HARVEY_GLYPHS;

/** A glyph ○◔◑◕●, a whole number of quarters 0..4 as think-cell reads it, or a fractional 0..1 share. */
export function harveyFraction(v: TableValue): number {
  if (typeof v === "string") return HARVEY_GLYPHS[v.trim()] ?? 0;
  if (!isNum(v)) return 0;
  return Math.max(0, Math.min(1, Number.isInteger(v) ? v / 4 : v));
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

/** A checkbox state as think-cell's 1, 2 and 0: true is a tick, false a cross, null an empty box. */
export function checkState(v: TableValue): boolean | null {
  if (typeof v === "boolean") return v;
  const t = checkWord(v);
  if (t in CHECK_CODES) return CHECK_CODES[t]!;
  if (CHECK_YES.has(t)) return true;
  if (CHECK_NO.has(t)) return false;
  return null;
}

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

function cellText(col: TableColumn, v: TableValue, kind: TableCellKind = col.kind): string {
  if (v == null || v === "") return "";
  if (kind === "number" || kind === "bar") {
    return isNum(v) ? fmtVal(v, col.prefix ?? "", col.suffix ?? "", col.decimals) : String(v);
  }
  return String(v);
}

/** Bold header text runs wider than body text; a word never breaks. */
const headerWordW = (header: string, fs: number) =>
  Math.max(0, ...header.split(/\s+/).map((w) => w.length)) * fs * 0.65;

const longestWord = (text: string, fs: number, bold = false) =>
  Math.max(0, ...text.split(/\s+/).map((w) => textWidth(w, fs, bold)));

/** The narrowest a column can go: no header or cell word breaks and a number keeps one line. */
function minWidth(col: TableColumn, rows: TableValue[][], ci: number, fs: number): number {
  const head = longestWord(col.header, fs, true) * 1.04 + PAD * 2;
  const cells = rows.map((r) => r[ci] ?? null);
  const cell = (v: TableValue, kind: CellKind) =>
    kind === "harvey" || kind === "check"
      ? fs * 1.4 + PAD * 2
      : kind === "number" || kind === "bar"
        ? textWidth(cellText(col, v, kind), fs) * 1.04 + PAD * 2 + (kind === "bar" ? 24 : 0)
        : longestWord(String(v ?? ""), fs) * 1.04 + PAD * 2;
  const kindOf = (v: TableValue): CellKind => (col.kind === "auto" ? autoKind(v) : col.kind);
  return Math.max(head, ...cells.map((v) => cell(v, kindOf(v))));
}

function naturalWidth(col: TableColumn, rows: TableValue[][], ci: number, fs: number): number {
  return Math.max(headerWordW(col.header, fs) + PAD * 2, contentWidth(col, rows, ci, fs));
}

function contentWidth(col: TableColumn, rows: TableValue[][], ci: number, fs: number): number {
  if (col.kind === "harvey" || col.kind === "check")
    return Math.max(FIXED_W[col.kind], col.header.length * fs * 0.6 + PAD * 2);
  if (col.kind === "auto") {
    const texts = rows.map((r) => r[ci] ?? null).filter((v) => autoKind(v) === "text");
    const textW = Math.max(headW(col.header, fs), ...texts.map((v) => textWidth(String(v), fs)));
    return Math.max(FIXED_W.harvey, textW * 1.04 + PAD * 2);
  }
  const cellsW = rows.map((r) => textWidth(cellText(col, r[ci] ?? null), fs));
  const w = Math.max(headW(col.header, fs), ...cellsW) * 1.04 + PAD * 2;
  return col.kind === "bar" ? Math.max(160, w) : Math.min(260, Math.max(48, w));
}

/** A header wraps past about 18 characters, so only that much of it sets the column width. */
const headW = (header: string, fs: number) =>
  Math.min(textWidth(header, fs, true), 18 * fs * CHAR_W);

const BAR_SHARE = 0.38;

/** Column widths from content; bar columns grow to about 38% of the table and the rest of the slack is shared. */
function columnWidths(state: TableState, fs: number): number[] {
  const min = state.columns.map((c, ci) => minWidth(c, state.rows, ci, fs));
  const nat = state.columns.map((c, ci) => Math.max(min[ci]!, naturalWidth(c, state.rows, ci, fs)));
  const total = nat.reduce((acc, w) => acc + w, 0);
  if (total >= state.widthPt) return squeeze(state, min, nat, total);
  const bars = state.columns.flatMap((c, i) => (c.kind === "bar" ? [i] : []));
  const barGoal = (state.widthPt * BAR_SHARE) / Math.max(1, bars.length);
  // A bar grows only into slack, never at the expense of the other columns' natural widths.
  const spare = (state.widthPt - total) / Math.max(1, bars.length);
  const grown = nat.map((w, i) =>
    bars.includes(i) ? Math.max(w, Math.min(barGoal, w + spare)) : w,
  );
  const left = state.widthPt - grown.reduce((acc, w) => acc + w, 0);
  if (left < 0) return grown.map((w) => (w * state.widthPt) / (state.widthPt - left));
  const flex = grown.map((w, i) => (FIXED_W[state.columns[i]!.kind as "harvey"] ? 0 : w));
  const flexSum = flex.reduce((acc, w) => acc + w, 0) || 1;
  return grown.map((w, i) => w + (left * flex[i]!) / flexSum);
}

/** Bars give up their slack first; then each column squeezes toward its minimum before any word shrinks. */
function squeeze(state: TableState, min: number[], nat: number[], total: number): number[] {
  const minSum = min.reduce((acc, w) => acc + w, 0);
  if (minSum >= state.widthPt) return min.map((w) => (w * state.widthPt) / minSum);
  // Bars give way first, then the other columns, and the row names last.
  const stage = (i: number) => (state.columns[i]!.kind === "bar" ? 0 : i === 0 ? 2 : 1);
  const w = [...nat];
  let over = total - state.widthPt;
  for (const s of [0, 1, 2]) {
    const ids = w.flatMap((_, i) => (stage(i) === s ? [i] : []));
    const slack = ids.reduce((acc, i) => acc + w[i]! - min[i]!, 0);
    const k = slack > 0 ? Math.min(1, over / slack) : 0;
    for (const i of ids) w[i] = w[i]! - (w[i]! - min[i]!) * k;
    over -= slack * k;
    if (over <= 0) break;
  }
  return w;
}

function headerSize(col: TableColumn, fs: number, w: number, h: number): number {
  return Math.min(
    fs,
    (fs * (w - PAD * 2)) / Math.max(1, headerWordW(col.header, fs)),
    fitText(col.header, fs, w - PAD * 2, h - 4, true),
  );
}

function layout(state: TableState): Grid {
  const n = Math.max(1, state.rows.length);
  const want = fontSizeOf(state);
  const firstH = Math.max(30, want * 2.2);
  const fs = Math.max(
    7,
    Math.min(want, Math.max(14, Math.min(want * 2.4, (state.heightPt - firstH - 4) / n)) * 0.6),
  );
  const w = columnWidths(state, fs);
  // The header grows to its most wrapped name (bold runs about 18% wider).
  const lines = Math.max(
    1,
    ...state.columns.map((c, ci) => wrapLines(c.header, fs * 1.18, w[ci]! - PAD * 2 - 2)),
  );
  const wantHeaderH = Math.max(firstH, lines * fs * 1.2 + 8);
  const rowH = Math.max(fs * 1.3, Math.min(want * 2.4, (state.heightPt - wantHeaderH - 4) / n));
  // Rows keep one line of text; a header too wrapped for what is left shrinks its type.
  const headerH = Math.min(wantHeaderH, Math.max(fs * 1.6, state.heightPt - 4 - rowH * n));
  const x = w.map((_, i) => w.slice(0, i).reduce((a, b) => a + b, 0));
  const barMax = state.columns.map((_, ci) =>
    Math.max(0, ...state.rows.map((r) => Math.abs(isNum(r[ci] ?? null) ? (r[ci] as number) : 0))),
  );
  const barNeg = state.columns.map((_, ci) =>
    Math.max(0, ...state.rows.map((r) => (isNum(r[ci] ?? null) ? -(r[ci] as number) : 0))),
  );
  const headerFs = Math.min(...state.columns.map((c, ci) => headerSize(c, fs, w[ci]!, headerH)));
  return { x, w, headerH, rowH, fs, barMax, barNeg, headerFs };
}

function rule(slide: Slide, y: number, w: number, color: string, weight: number): void {
  const line = slide.shapes.addLine("Straight", { left: 0, top: y, width: w, height: 0 });
  line.lineFormat.color = color;
  line.lineFormat.weight = weight;
}

function drawHeader(slide: Slide, state: TableState, g: Grid): void {
  state.columns.forEach((col, ci) => {
    addLabel(
      slide,
      col.header,
      { left: g.x[ci]! + PAD, top: 0, width: g.w[ci]! - PAD * 2, height: g.headerH - 4 },
      {
        size: g.headerFs,
        color: INK,
        bold: true,
        align: ci === 0 ? "Left" : col.kind === "number" ? "Right" : "Center",
        valign: "Bottom",
      },
    );
  });
  rule(slide, g.headerH, state.widthPt, state.accentColor, 1.5);
}

/** An inline think-cell bar: outlined grey bar with its value set just past the end. */
function drawBar(
  slide: Slide,
  state: TableState,
  g: Grid,
  ci: number,
  top: number,
  v: TableValue,
): void {
  const col = state.columns[ci]!;
  const label = cellText(col, v, "bar");
  const natural = Math.max(28, label.length * g.fs * CHAR_W + 6);
  // A narrow column shrinks the value label rather than letting it run into the next column.
  const labelW = Math.min(natural, g.w[ci]! - PAD * 2);
  const span = Math.max(0, g.w[ci]! - PAD * 2 - labelW);
  const neg = g.barNeg[ci]!;
  const pos = Math.max(0, ...state.rows.map((r) => (isNum(r[ci] ?? null) ? (r[ci] as number) : 0)));
  const unit = pos + neg > 0 ? span / (pos + neg) : 0;
  const len = isNum(v) ? Math.abs(v) * unit : 0;
  const h = Math.min(g.rowH * 0.62, 14);
  // Negative values hang left of the zero line; every label starts right of the bar or the zero line.
  const zero = g.x[ci]! + PAD + neg * unit;
  const x0 = isNum(v) && v < 0 ? zero - len : zero;
  if (len > 0) {
    const bar = slide.shapes.addGeometricShape("Rectangle", {
      left: x0,
      top: top + (g.rowH - h) / 2,
      width: len,
      height: h,
    });
    bar.fill.setSolidColor(state.barColor);
    bar.lineFormat.color = INK;
    bar.lineFormat.weight = 0.5;
  }
  addLabel(
    slide,
    label,
    { left: Math.max(zero, x0 + len) + (len > 0 ? 3 : 0), top, width: labelW, height: g.rowH },
    { size: (g.fs * labelW) / natural, color: INK, bold: true, align: "Left", wrap: false },
  );
}

function drawCell(slide: Slide, state: TableState, g: Grid, ri: number, ci: number): void {
  const col = state.columns[ci]!;
  const kind = resolveKind(state, ri, ci);
  const v = state.rows[ri]![ci] ?? null;
  const top = g.headerH + 2 + ri * g.rowH;
  const cx = g.x[ci]! + g.w[ci]! / 2;
  const cy = top + g.rowH / 2;
  const d = Math.min(g.rowH * 0.66, 15);
  if (kind === "harvey") {
    if (v != null && v !== "")
      addHarveyBall(slide, cx, cy, d, harveyFraction(v), {
        fillColor: state.accentColor,
        borderWeight: 0.75,
      });
    return;
  }
  if (kind === "check") return addCheckbox(slide, cx, cy, d * 0.8, checkState(v));
  if (kind === "bar") return drawBar(slide, state, g, ci, top, v);
  const text = cellText(col, v, kind);
  addLabel(
    slide,
    text,
    { left: g.x[ci]! + PAD, top, width: g.w[ci]! - PAD * 2, height: g.rowH },
    {
      size: fitText(text, g.fs, g.w[ci]! - PAD * 2, g.rowH),
      color: INK,
      align: kind === "number" && col.kind !== "auto" ? "Right" : ci === 0 ? "Left" : "Center",
    },
  );
}

/** A think-cell table: auto-sized text cells, Harvey balls, checkboxes and inline bars under a ruled header. */
export function renderTable(slide: Slide, state: TableState): void {
  const g = layout(state);
  drawHeader(slide, state, g);
  state.rows.forEach((row, ri) => {
    row.forEach((_, ci) => {
      if (ci < state.columns.length) drawCell(slide, state, g, ri, ci);
    });
    const y = g.headerH + 2 + (ri + 1) * g.rowH;
    if (ri < state.rows.length - 1) rule(slide, y, state.widthPt, HAIR, 0.5);
    else rule(slide, y, state.widthPt, INK, 0.75);
  });
}

export const tableComponent: PptxComponent<TableState> = {
  type: "reducto.table",
  fallback: (state) =>
    chartFallback(state, (slide) => {
      const frame = slide.shapes.addGeometricShape("Rectangle", {
        left: 0,
        top: 0,
        width: state.widthPt,
        height: state.heightPt,
      });
      frame.fill.clear();
      frame.lineFormat.visible = false;
      renderTable(slide, state);
    }),
};
