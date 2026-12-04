import type { PptxComponent } from "@reductoai/pptx/components";
import type { Slide } from "./native-chart.ts";
import {
  chartFallback,
  type ConnectPoint,
  type Datasheet,
  THEME_FONT,
  addLabel,
  dataDecimals,
  fmtVal,
  fontSizeOf,
  isDark,
  shrinkFloor,
  textWidth,
  fitWrapped,
  wrapLines,
  boxesMeet,
  type Rect,
} from "./shared.ts";
import { spread } from "./lines.ts";

export type MekkoColumn = {
  label: string;
  values: number[];
  /** Column width on a unit-axis Mekko (think-cell's Width row); the column total when unset. */
  width?: number;
  /** The category's 100%= value: % cells stand for that share of it. */
  hundred?: number;
};

export type MekkoState = {
  widthPt: number;
  heightPt: number;
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  unitPrefix?: string;
  unitSuffix?: string;
  /** Label decimals; by default as many as the most precise cell. */
  decimals?: number;
  series: { name: string; color: string }[];
  columns: MekkoColumn[];
  bracket?: { from: number; to: number; label?: string } | null;
  /** Show the 0-100% value axis; think-cell hides it and names series left of the first column. */
  percentAxis?: boolean;
  /** "unit": columns are as tall as their totals on one scale and segments show values, think-cell's Mekko with unit axis. */
  axis?: "percent" | "unit";
  /** think-cell's Other Series: segments under cutoff% of their column merge into one segment on top. */
  other?: { cutoff: number; name?: string; color?: string } | null;
  /** The datasheet has think-cell's 100%= row under the categories. */
  baseRow?: boolean;
  /** The datasheet has think-cell's Width (X extent) row under the categories. */
  widthRow?: boolean;
  /** The datasheet runs categories down column A, think-cell's Transpose Rows and Columns. */
  transposed?: boolean;
  datasheet?: Datasheet;
};

type Seg = { name: string; color: string; val: number };

/** A column's segments bottom-up, small ones folded into the Other segment on top. */
export function columnSegments(state: MekkoState, ci: number): Seg[] {
  const col = state.columns[ci];
  if (!col) return [];
  const total = col.values.reduce((a, b) => a + Math.max(0, b), 0) || 1;
  const cut = state.other ? Math.max(0, state.other.cutoff) / 100 : 0;
  let rest = 0;
  const segs: Seg[] = [];
  for (const [ser, si] of stackOrder(state)) {
    const val = Math.max(0, col.values[si] ?? 0);
    if (val <= 0) continue;
    if (val / total < cut) rest += val;
    else segs.push({ name: ser.name, color: ser.color, val });
  }
  if (rest > 0)
    segs.push({
      name: state.other?.name ?? "Other",
      color: state.other?.color ?? "#D9D9D9",
      val: rest,
    });
  return segs;
}

export const DEFAULT_MEKKO: MekkoState = {
  widthPt: 864,
  heightPt: 392,
  unitPrefix: "$",
  unitSuffix: "B",
  series: [
    { name: "Enterprise", color: "#1E3A5F" },
    { name: "Mid-Market", color: "#2E6F9E" },
    { name: "SMB", color: "#7CB4D8" },
    { name: "Self-Serve", color: "#CBD5E1" },
  ],
  columns: [
    { label: "North America", values: [26, 14, 8, 4] },
    { label: "EMEA", values: [13, 10, 6, 3] },
    { label: "APAC", values: [6, 7, 6, 5] },
    { label: "LATAM", values: [2, 3, 4, 3] },
  ],
  bracket: { from: 0, to: 1 },
};

type Frame = {
  fs: number;
  widthPt: number;
  seriesW: number;
  plotX: number;
  plotY: number;
  plotW: number;
  plotH: number;
  padLeft: number;
  prefix: string;
  suffix: string;
  decimals: number;
  colTotals: number[];
  grandTotal: number;
  maxTotal: number;
};
type ColRect = { x: number; w: number; total: number };

function rule(
  slide: Slide,
  box: { left: number; top: number; width: number; height: number },
  color: string,
  weight: number,
) {
  const line = slide.shapes.addLine("Straight", box);
  line.lineFormat.color = color;
  line.lineFormat.weight = weight;
}

function drawPercentAxis(slide: Slide, f: Frame): void {
  for (const pct of [0, 25, 50, 75, 100]) {
    const y = f.plotY + f.plotH * (1 - pct / 100);
    addLabel(
      slide,
      `${pct}%`,
      { left: 0, top: y - f.fs * 0.7, width: f.padLeft - 6, height: f.fs * 1.4 },
      { size: f.fs, color: "#000000", align: "Right" },
    );
    if (pct > 0 && pct < 100)
      rule(slide, { left: f.plotX - 3, top: y, width: 3, height: 0 }, "#CBD5E1", 0.75);
  }
}

/** think-cell labels a Mekko segment with its share of the column only. */
function segmentLabel(w: number, segH: number, segPct: number, f: Frame): string | null {
  if (w < textWidth("00%", f.fs * 0.8) + 4 || segH < f.fs * 0.9) return null;
  return `${Math.round(segPct)}%`;
}

function drawSegments(slide: Slide, state: MekkoState, ci: number, rect: ColRect, f: Frame): void {
  const { x, w, total } = rect;
  const colH = columnHeight(state, f, total);
  let cursorBottom = f.plotY + f.plotH;
  columnSegments(state, ci).forEach((ser) => {
    const val = ser.val;
    const segH = (val / (total || 1)) * colH;
    const segY = cursorBottom - segH;
    cursorBottom = segY;
    const shape = slide.shapes.addGeometricShape("Rectangle", {
      left: x,
      top: segY,
      width: w,
      height: segH,
    });
    shape.fill.setSolidColor(ser.color);
    shape.lineFormat.color = "#FFFFFF";
    shape.lineFormat.weight = 1;
    const label =
      state.axis === "unit"
        ? valueLabel(w, segH, fmtVal(val, f.prefix, f.suffix, f.decimals), f)
        : segmentLabel(w, segH, (val / (total || 1)) * 100, f);
    if (!label) return;
    const tf = shape.textFrame;
    tf.leftMargin = 2;
    tf.rightMargin = 2;
    tf.topMargin = 0;
    tf.bottomMargin = 0;
    tf.verticalAlignment = "Middle";
    tf.wordWrap = false;
    tf.textRange.text = label;
    tf.textRange.paragraphFormat.horizontalAlignment = "Center";
    Object.assign(tf.textRange.font, {
      name: THEME_FONT,
      size: w >= textWidth(label, f.fs) + 6 && segH >= f.fs * 1.4 ? f.fs : f.fs * 0.8,
      bold: false,
      color: isDark(ser.color) ? "#FFFFFF" : "#000000",
    });
  });
}

const COL_GAP = 1.5;

function valueLabel(w: number, segH: number, text: string, f: Frame): string | null {
  return w < textWidth(text, f.fs * 0.8) + 4 || segH < f.fs * 0.9 ? null : text;
}

/** A column's height: the full plot, or on a unit axis its total on the shared scale. */
function columnHeight(state: MekkoState, f: Frame, total: number): number {
  return state.axis === "unit" ? (total / f.maxTotal) * f.plotH : f.plotH;
}

function columnRects(state: MekkoState, f: Frame): ColRect[] {
  const usableW = f.plotW - COL_GAP * Math.max(0, state.columns.length - 1);
  let cursorX = f.plotX;
  const basis = state.columns.map((c, i) =>
    state.axis === "unit" ? Math.max(0, c.width ?? f.colTotals[i]!) : f.colTotals[i]!,
  );
  const sum = basis.reduce((a, b) => a + b, 0) || 1;
  let k = usableW / sum;
  for (let i = 0; i < 3; i++) {
    const thin = basis.filter((b) => b * k < 8);
    const rest = sum - thin.reduce((a, b) => a + b, 0);
    if (rest > 0) k = Math.max(0, usableW - 8 * thin.length) / rest;
  }
  return f.colTotals.map((total, i) => {
    const w = Math.max(8, basis[i]! * k);
    const rect = { x: cursorX, w, total };
    cursorX += w + COL_GAP;
    return rect;
  });
}

type Placed = { text: string; box: Rect; size: number };

/** Category names: each wraps within its slot and shrinks to fit; one that still overlaps drops a row. */
function catLayout(state: MekkoState, fs: number, rects: ColRect[]) {
  const slotOf = (r: ColRect) => r.w + COL_GAP - 2;
  const placed = state.columns.map((col, ci) => {
    const slot = slotOf(rects[ci]!);
    const word = Math.max(...col.label.split(/\s+/).map((w) => textWidth(w, fs)));
    const floor = shrinkFloor(fs, 0.6);
    const start = Math.max(floor, Math.min(fs, (fs * slot) / (word + 4)));
    const { size } = fitWrapped(col.label, start, slot - 4, { maxLines: 2, floor });
    const fits = wrapLines(col.label, size, slot - 4) <= 2 && word * (size / fs) + 4 <= slot;
    const width = fits ? slot : Math.min(textWidth(col.label, size) + 8, state.widthPt);
    const cx = rects[ci]!.x + rects[ci]!.w / 2;
    const left = Math.max(0, Math.min(cx - width / 2, state.widthPt - width));
    const lines = fits ? wrapLines(col.label, size, slot - 4) : 1;
    // Rows stack by ink: the wrapped text's widest line, or the whole label on one line.
    const iw = fits ? Math.min(slot - 4, textWidth(col.label, size)) : textWidth(col.label, size);
    const ink = { left: Math.max(left, Math.min(cx - iw / 2, left + width - iw)), width: iw };
    return { text: col.label, size, lines, left, width, row: 0, fits, ink };
  });
  const lineH = fs * 1.2;
  const pitch = Math.max(1, ...placed.map((p) => p.lines)) * lineH + 2;
  const rows: { left: number; width: number }[][] = [];
  for (const p of [...placed].sort((a, b) => Number(b.fits) - Number(a.fits))) {
    const a = p.ink;
    const free = (row: { left: number; width: number }[]) =>
      row.every((q) => a.left >= q.left + q.width + 3 || q.left >= a.left + a.width + 3);
    p.row = rows.findIndex(free);
    if (p.row < 0) p.row = rows.push([]) - 1;
    rows[p.row]!.push(a);
  }
  return { placed, pitch, height: Math.max(1, rows.length) * pitch + 4 };
}

/** Column totals: each shrinks toward its slot and climbs over any neighbour label or taller column it meets. */
function placeTotals(state: MekkoState, f: Frame, rects: ColRect[]): Placed[] {
  const out: Placed[] = [];
  const base = f.plotY + f.plotH;
  const bodies: Rect[] = rects.map((r) => {
    const h = columnHeight(state, f, r.total);
    return { left: r.x, top: base - h, width: r.w, height: h };
  });
  rects.forEach((r, ci) => {
    const text = fmtVal(r.total, f.prefix, f.suffix, f.decimals);
    const tw = textWidth(text, f.fs);
    const size = Math.max(
      shrinkFloor(f.fs),
      Math.min(f.fs, (f.fs * (r.w + COL_GAP + 4)) / (tw + 4)),
    );
    const width = Math.max(r.w + 8, (tw * size) / f.fs + 6);
    const h = size * 1.5;
    const lo = state.percentAxis ? 0 : f.plotX - 4;
    const hi = state.percentAxis ? f.plotX + f.plotW + 4 : state.widthPt;
    const left = Math.max(lo, Math.min(r.x + r.w / 2 - width / 2, hi - width));
    const box = { left, top: bodies[ci]!.top - h - 2, width, height: h };
    // The ink is the text's own width, centred in its box, not the column-wide box.
    const inkW = (tw * size) / f.fs + 2;
    const ink = () => ({
      left: box.left + (box.width - inkW) / 2,
      width: inkW,
      height: h - 3,
      top: box.top + 3,
    });
    for (let guard = 0; guard < 2 * rects.length; guard++) {
      const hit = [...out.map((o) => o.box), ...bodies].find((o) => boxesMeet(ink(), o));
      if (!hit) break;
      box.top = hit.top - h;
    }
    out.push({ text, box, size });
  });
  return out;
}

function drawColumns(slide: Slide, state: MekkoState, f: Frame) {
  const rects = columnRects(state, f);
  state.columns.forEach((_, ci) => drawSegments(slide, state, ci, rects[ci]!, f));
  const totals = placeTotals(state, f, rects);
  for (const t of totals)
    addLabel(slide, t.text, t.box, { size: t.size, color: "#000000", valign: "Bottom" });
  const cats = catLayout(state, f.fs, rects);
  for (const c of cats.placed)
    addLabel(
      slide,
      c.text,
      {
        left: c.left,
        top: f.plotY + f.plotH + 4 + c.row * cats.pitch,
        width: c.width,
        height: c.lines * f.fs * 1.2 + 4,
      },
      { size: c.size, color: "#000000", valign: "Top" },
    );
  rule(
    slide,
    { left: f.plotX, top: f.plotY + f.plotH, width: f.plotW, height: 0 },
    "#000000",
    0.75,
  );
  if (state.percentAxis)
    rule(slide, { left: f.plotX, top: f.plotY, width: 0, height: f.plotH }, "#000000", 0.75);
  return { rects, totals };
}

/** A bracket's line and label extents: over its columns, the label as wide as its text. */
function bracketGeom(bracket: NonNullable<MekkoState["bracket"]>, rects: ColRect[], f: Frame) {
  const fromIdx = Math.min(bracket.from, bracket.to);
  const toIdx = Math.max(bracket.from, bracket.to);
  const a = rects[fromIdx];
  const b = rects[toIdx];
  if (!a || !b) return null;
  const bx = a.x + 2;
  const bw = Math.max(10, b.x + b.w - a.x - 4);
  const spanSum = f.colTotals.slice(fromIdx, toIdx + 1).reduce((acc, v) => acc + v, 0);
  const spanPct = Math.round((spanSum / f.grandTotal) * 100);
  const text =
    bracket.label?.trim() ||
    `${fmtVal(spanSum, f.prefix, f.suffix, f.decimals)} (${spanPct}% of total)`;
  const lw = Math.min(f.widthPt, Math.max(bw, textWidth(text, f.fs) + 8));
  const lx = Math.max(0, Math.min(bx + bw / 2 - lw / 2, f.widthPt - lw));
  return { bx, bw, lx, lw, text };
}

/** The bracket line's height: just above every total under the bracket or its label. */
function bracketTop(state: MekkoState, rects: ColRect[], totals: Placed[], f: Frame): number {
  const g = state.bracket ? bracketGeom(state.bracket, rects, f) : null;
  if (!g) return Infinity;
  const x0 = Math.min(g.bx, g.lx);
  const x1 = Math.max(g.bx + g.bw, g.lx + g.lw);
  const under = totals.filter((t) => t.box.left + 2 < x1 && t.box.left + t.box.width - 2 > x0);
  return Math.min(Infinity, ...under.map((t) => t.box.top)) - 6;
}

function drawBracket(
  slide: Slide,
  state: MekkoState,
  rects: ColRect[],
  totals: Placed[],
  f: Frame,
) {
  const g = bracketGeom(state.bracket!, rects, f);
  if (!g) return;
  const { bx, bw, lx, lw, text } = g;
  const by = bracketTop(state, rects, totals, f);
  rule(slide, { left: bx, top: by, width: bw, height: 0 }, "#475569", 1);
  for (const tx of [bx, bx + bw])
    rule(slide, { left: tx, top: by, width: 0, height: 7 }, "#475569", 1);
  addLabel(
    slide,
    text,
    { left: lx, top: by - f.fs * 1.5 - 2, width: lw, height: f.fs * 1.5 },
    { size: f.fs, color: "#000000", valign: "Bottom" },
  );
}

/** think-cell stacks the sheet's first series on top, so the bottom segment is the last series. */
const stackOrder = (state: MekkoState) =>
  state.series.map((ser, si) => [ser, si] as const).reverse();

/** think-cell series labels: each name beside its segment in the last column, clear of the % axis. */
function drawSeriesLabels(
  slide: Slide,
  state: MekkoState,
  rects: ColRect[],
  f: Frame,
  ceiling: number,
): void {
  const ci = state.percentAxis ? rects.length - 1 : 0;
  const last = rects[ci];
  if (!last) return;
  const shown = columnSegments(state, ci);
  const room = f.plotY + f.plotH - ceiling;
  const need = (size: number) =>
    shown.reduce((acc, ser) => acc + wrapLines(ser.name, size, f.seriesW - 8) * size * 1.2, 0);
  let size = f.fs;
  while (size > shrinkFloor(f.fs, 0.6) && need(size) > room)
    size = Math.max(shrinkFloor(f.fs, 0.6), size * 0.9);
  let bottom = f.plotY + f.plotH;
  const items: { name: string; y: number; h: number }[] = [];
  for (const ser of shown) {
    const segH = (ser.val / (last.total || 1)) * columnHeight(state, f, last.total);
    bottom -= segH;
    const h = wrapLines(ser.name, size, f.seriesW - 8) * size * 1.2;
    items.push({ name: ser.name, y: bottom + segH / 2, h });
  }
  spread(items, size * 1.2, ceiling, f.plotY + f.plotH);
  for (const it of items)
    addLabel(
      slide,
      it.name,
      {
        left: state.percentAxis ? last.x + last.w + 6 : last.x - f.seriesW - 6,
        top: it.y - it.h / 2 - size * 0.2,
        width: f.seriesW,
        height: it.h + size * 0.4,
      },
      { size, color: "#000000", align: state.percentAxis ? "Left" : "Right" },
    );
}

function mekkoFrame(state: MekkoState): Frame {
  const fs = fontSizeOf(state);
  const seriesW = Math.min(
    Math.max(40, state.widthPt * 0.3),
    Math.max(
      40,
      ...[...state.series, ...(state.other ? [{ name: state.other.name ?? "Other" }] : [])].map(
        (x) => textWidth(x.name, fs) + 8,
      ),
    ),
  );
  const padLeft = state.percentAxis ? textWidth("100%", fs) + 16 : seriesW + 6;
  const padTop = (state.bracket ? 3.6 : 2) * (fs + 6);
  const colTotals = state.columns.map((c) => c.values.reduce((a, b) => a + Math.max(0, b), 0));
  const f: Frame = {
    plotX: padLeft,
    plotY: padTop,
    plotW: state.widthPt - padLeft - (state.percentAxis ? seriesW + 6 : 4),
    plotH: 0,
    fs,
    seriesW,
    widthPt: state.widthPt,
    padLeft,
    prefix: state.unitPrefix ?? "",
    suffix: state.unitSuffix ?? "",
    decimals: state.decimals ?? dataDecimals(state.columns.flatMap((c) => c.values)),
    colTotals,
    grandTotal: colTotals.reduce((a, b) => a + b, 0) || 1,
    maxTotal: Math.max(1e-9, ...colTotals),
  };
  const rects = columnRects(state, f);
  f.plotH = state.heightPt - padTop - catLayout(state, fs, rects).height - 2;
  for (let i = 0; i < 3; i++) {
    const totals = placeTotals(state, f, rects);
    const span = bracketTop(state, rects, totals, f);
    const room = Math.min(...totals.map((t) => t.box.top), span - fs * 1.5 - 2) - 2;
    f.plotY -= room;
    f.plotH += room;
  }
  return f;
}

/** Where a universal connector can attach: each segment's top corners and each column's base corners. */
export function mekkoPoints(state: MekkoState): ConnectPoint[] {
  const f = mekkoFrame(state);
  const base = f.plotY + f.plotH;
  return columnRects(state, f).flatMap(({ x, w, total }, ci) => {
    const col = state.columns[ci]!;
    const pair = (id: string, label: string, y: number): ConnectPoint[] => [
      { id: `${col.label}|${id}|a`, label: `${col.label} · ${label} left`, x, y },
      { id: `${col.label}|${id}|b`, label: `${col.label} · ${label} right`, x: x + w, y },
    ];
    const points = pair("", "base", base);
    let top = base;
    columnSegments(state, ci).forEach((ser) => {
      top -= (ser.val / (total || 1)) * columnHeight(state, f, total);
      points.push(...pair(ser.name, ser.name, top));
    });
    return points;
  });
}

export function renderMekko(slide: Slide, state: MekkoState): void {
  const f = mekkoFrame(state);
  if (state.percentAxis) drawPercentAxis(slide, f);
  const { rects, totals } = drawColumns(slide, state, f);
  if (state.bracket) drawBracket(slide, state, rects, totals, f);
  const g = state.bracket ? bracketGeom(state.bracket, rects, f) : null;
  const left = state.percentAxis ? (rects.at(-1)?.x ?? 0) : f.plotX;
  const covers = g && (state.percentAxis ? g.lx + g.lw > left : g.lx < left);
  drawSeriesLabels(slide, state, rects, f, covers ? bracketTop(state, rects, totals, f) + 2 : 0);
}

export const mekkoComponent: PptxComponent<MekkoState> = {
  type: "reducto.mekko",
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
      renderMekko(slide, state);
    }),
};
