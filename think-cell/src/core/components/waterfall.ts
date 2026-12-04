import type { PptxComponent } from "@reductoai/pptx/components";
import {
  type Band,
  type Squash,
  type ValueBreak,
  bandAt,
  bandExtent,
  breakScale,
  clearOfBand,
  drawBreakBand,
  drawCategoryBreak,
} from "./breaks.ts";
import { addNativeBars, type NativeSeries, type Slide } from "./native-chart.ts";
import { addElbowArrow, addLevelArrow, pillWidth } from "./primitives.ts";
import {
  chartFallback,
  type ConnectPoint,
  type Datasheet,
  addLabel,
  dataDecimals,
  fmtVal,
  fontSizeOf,
  isDark,
  shrinkFloor,
  textWidth,
  fitWrapped,
  wrapLines,
} from "./shared.ts";

export type WaterfallColumn =
  /** `restart`: think-cell's deleted connector; the column starts a new summation from 0. */
  | { label: string; kind: "step"; values: number[]; restart?: boolean; hundred?: number }
  | { label: string; kind: "total"; hundred?: number };

export type DiffArrow = {
  from: string;
  to: string;
  mode: "percent" | "delta";
  /** "level" (default) brackets the two levels; "total" bridges over the columns between them. */
  kind?: "level" | "total";
};

export type WaterfallState = {
  widthPt: number;
  heightPt: number;
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  unitPrefix?: string;
  unitSuffix?: string;
  /** Decimals of every label; by default those of the most precise value. */
  decimals?: number;
  series: { name: string; color: string }[];
  totalColor: string;
  columns: WaterfallColumn[];
  arrows: DiffArrow[];
  /** Value axis break: the range from..to is cut out of every column that spans it. */
  valueBreak?: ValueBreak | null;
  /** Category axis breaks: a `//` mark on the baseline just before each named column. */
  categoryBreaks?: string[];
  /** Label every floating column's net change above it (think-cell's opt-in total label). */
  stepTotals?: boolean;
  /** think-cell's category label row: below the columns, or dragged above the plot. */
  categoryAxis?: "bottom" | "top";
  /** Show the series legend; by default only when there is more than one series. */
  showLegend?: boolean;
  /** The datasheet has think-cell's 100%= row under the categories. */
  baseRow?: boolean;
  /** The datasheet runs categories down column A, think-cell's Transpose Rows and Columns. */
  transposed?: boolean;
  datasheet?: Datasheet;
};

export const DEFAULT_WATERFALL: WaterfallState = {
  widthPt: 864,
  heightPt: 392,
  unitPrefix: "",
  unitSuffix: "",
  series: [
    { name: "Product", color: "#64748B" },
    { name: "Services", color: "#CBD5E1" },
  ],
  totalColor: "#2563EB",
  columns: [
    { label: "B2B", kind: "step", values: [14, 7] },
    { label: "B2C", kind: "step", values: [20, 9] },
    { label: "Revenue", kind: "total" },
    { label: "COGS", kind: "step", values: [-10, -5] },
    { label: "Gross margin", kind: "total" },
    { label: "SG&A", kind: "step", values: [-7, -5] },
    { label: "EBIT", kind: "total" },
  ],
  arrows: [{ from: "Revenue", to: "Gross margin", mode: "percent" }],
};

const INK = "#000000";

/** One number format for every label: the given decimals or the datasheet's. */
const waterfallDecimals = (state: WaterfallState) =>
  state.decimals ?? dataDecimals(state.columns.flatMap((c) => (c.kind === "step" ? c.values : [])));
const GAP_WIDTH = 70;

type Interval = { lo: number; hi: number };
type Piece = Interval & { value: number; series: number };
/** `start`, `end` and piece bounds are on the drawn (break-squashed) scale; the raw ones label it. */
type Solved = {
  label: string;
  kind: "step" | "total";
  start: number;
  end: number;
  rawStart: number;
  rawEnd: number;
  pieces: Piece[];
};

const isRestart = (state: WaterfallState, ci: number) => {
  const col = state.columns[ci];
  return col?.kind === "step" && !!col.restart;
};

/** Runs the columns into floating pieces; a total's series index is the series count. */
function solve(state: WaterfallState): { cols: Solved[]; min: number; max: number } {
  const cols: Solved[] = [];
  let running = 0;
  let min = 0;
  let max = 0;
  for (const col of state.columns) {
    if (col.kind === "step" && col.restart) running = 0;
    const start = col.kind === "total" ? 0 : running;
    const pieces: Piece[] = [];
    if (col.kind === "total") {
      pieces.push({
        lo: Math.min(0, running),
        hi: Math.max(0, running),
        value: running,
        series: state.series.length,
      });
    } else {
      let up = running;
      let down = running;
      col.values.forEach((v, si) => {
        if (!v) return;
        const lo = v > 0 ? up : down + v;
        pieces.push({ lo, hi: lo + Math.abs(v), value: v, series: si });
        if (v > 0) up += v;
        else down += v;
        running += v;
      });
    }
    for (const pc of pieces) {
      min = Math.min(min, pc.lo);
      max = Math.max(max, pc.hi);
    }
    cols.push({
      label: col.label,
      kind: col.kind,
      start,
      end: running,
      rawStart: start,
      rawEnd: running,
      pieces,
    });
  }
  return { cols, min, max: max > 0 ? max : 1 };
}

/** Moves every bound onto the drawn scale; raw values stay for the labels. */
function squashCols(cols: Solved[], sq: Squash): Solved[] {
  return cols.map((col) => ({
    ...col,
    start: sq.squash(col.start),
    end: sq.squash(col.end),
    pieces: col.pieces.map((pc) => ({ ...pc, lo: sq.squash(pc.lo), hi: sq.squash(pc.hi) })),
  }));
}

/** A column think-cell draws as a visible base point: a total, or a lone first value from zero. */
const onBase = (col: Solved) =>
  col.kind === "total" || (col.rawStart === 0 && col.pieces.length === 1);

/** The colour of a column drawn on the base series. */
const baseColor = (state: WaterfallState, col: Solved) =>
  col.kind === "total"
    ? state.totalColor || "#2563EB"
    : (state.series[col.pieces[0]!.series]?.color ?? null);

/**
 * Native stacked-column series: a hidden base, then each series split four ways so Office stacks a column's
 * positives up from its start level and its negatives down from it, on either side of zero.
 */
function nativeSeries(state: WaterfallState, cols: Solved[]): NativeSeries[] {
  const logical = [...state.series, { name: "Total", color: state.totalColor || "#2563EB" }];
  const L = logical.length;
  const group = (tag: string, reversed: boolean) =>
    (reversed ? [...logical].reverse() : logical).map((s) => ({
      name: `${s.name} ${tag}`,
      color: s.color,
      values: [] as number[],
    }));
  const out: NativeSeries[] = [
    { name: "Base +", color: null, values: [], pointColors: [] },
    { name: "Base -", color: null, values: [], pointColors: [] },
    ...group("- above", true),
    ...group("+ above", false),
    ...group("+ below", true),
    ...group("- below", false),
  ];
  const slot = (g: number, si: number) => 2 + g * L + (g % 2 === 0 ? L - 1 - si : si);
  for (const col of cols) {
    const lo = Math.min(...col.pieces.map((p) => p.lo), col.end);
    const hi = Math.max(...col.pieces.map((p) => p.hi), col.end);
    const row = new Array<number>(out.length).fill(0);
    const visible = onBase(col) ? baseColor(state, col) : null;
    out[0]!.pointColors!.push(visible);
    out[1]!.pointColors!.push(visible);
    if (onBase(col)) {
      row[0] = Math.max(0, col.end);
      row[1] = Math.min(0, col.end);
      row.forEach((v, i) => out[i]!.values.push(v));
      continue;
    }
    row[0] = Math.max(0, lo);
    row[1] = Math.min(0, hi);
    for (const pc of col.pieces) {
      const pos = pc.value > 0;
      row[slot(pos ? 1 : 0, pc.series)]! += Math.max(0, pc.hi - Math.max(pc.lo, 0));
      row[slot(pos ? 2 : 3, pc.series)]! -= Math.max(0, Math.min(pc.hi, 0) - pc.lo);
    }
    row.forEach((v, i) => out[i]!.values.push(v));
  }
  return out;
}

type Frame = {
  plotX: number;
  plotY: number;
  plotW: number;
  barH: number;
  slotW: number;
  barW: number;
  yOf: (v: number) => number;
  band: Band | null;
  catLines: number;
  /** The category row's top when it sits above the plot. */
  catTop?: number;
};

/** A lone step too thin for its value labels it just outside, above a rise and below a fall. */
function outsideLabel(
  slide: Slide,
  text: string,
  y: number,
  up: boolean,
  x: number,
  f: Frame,
  fs: number,
) {
  const width = Math.max(f.barW, textWidth(text, fs - 1) + 4);
  const left = x + f.barW / 2 - width / 2;
  const top = up ? y - fs - 3 : y + 1;
  addLabel(
    slide,
    text,
    { left, top, width, height: fs + 2 },
    { size: fs - 1, color: INK, valign: up ? "Bottom" : "Top" },
  );
}

function drawSegmentLabels(
  slide: Slide,
  state: WaterfallState,
  col: Solved,
  x: number,
  f: Frame,
): void {
  const fs = fontSizeOf(state);
  const fmt = (v: number) =>
    fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", waterfallDecimals(state));
  if (col.kind === "total" || (col.rawStart === 0 && col.pieces.length === 1)) return;
  for (const pc of col.pieces) {
    let { yTop: top, yBot } = clearOfBand(f.band, f.yOf(pc.hi), f.yOf(pc.lo), fs + 3);
    // A segment across the baseline labels its larger side, off the axis line.
    const zero = f.yOf(0);
    if (zero > top + 1 && zero < yBot - 1)
      [top, yBot] = zero - top >= yBot - zero ? [top, zero - 1] : [zero + 1, yBot];
    const h = yBot - top;
    if (h < fs + 3) {
      if (col.pieces.length === 1)
        outsideLabel(slide, fmt(pc.value), pc.value >= 0 ? top : yBot, pc.value >= 0, x, f, fs);
      continue;
    }
    const color = state.series[pc.series]?.color ?? "#94A3B8";
    // A value wider than its bar shrinks to fit, and hides when that would make it too small.
    const text = fmt(pc.value);
    const size = Math.min(fs - 1, ((fs - 1) * (f.barW - 4)) / textWidth(text, fs - 1));
    if (size < (fs - 1) * 0.7) continue;
    addLabel(
      slide,
      text,
      { left: x, top, width: f.barW, height: h },
      { size, color: isDark(color) ? "#FFFFFF" : INK },
    );
  }
}

type ColGeom = { x: number; w: number; endVal: number; endY: number; inkR: number };

function drawColumns(
  slide: Slide,
  state: WaterfallState,
  cols: Solved[],
  series: NativeSeries[],
  f: Frame,
): Map<string, ColGeom> {
  const fs = fontSizeOf(state);
  const fmt = (v: number) =>
    fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", waterfallDecimals(state));
  const geom = new Map<string, ColGeom>();
  let catTop = f.catTop ?? f.plotY + f.barH + 6;
  const legs = levelLegs(state, cols, f);
  cols.forEach((col, ci) => {
    const { x, hi, lo } = columnSpan(cols, f, ci);
    const g = { x, w: f.barW, endVal: col.rawEnd, endY: f.yOf(col.end), inkR: x + f.barW };
    geom.set(col.label, g);
    if (f.band && f.yOf(hi) <= f.band.top && f.yOf(lo) >= f.band.bottom) {
      drawBreakBand(slide, f.band, x, f.barW);
    }

    if (ci > 0 && !isRestart(state, ci)) {
      const prevX = f.plotX + (ci - 1) * f.slotW + (f.slotW + f.barW) / 2;
      const conn = slide.shapes.addLine("Straight", {
        left: prevX,
        top: f.yOf(cols[ci - 1]!.end),
        width: x - prevX,
        height: 0,
      });
      conn.lineFormat.color = INK;
      conn.lineFormat.weight = 0.25;
      conn.lineFormat.presetDash = "lgDash";
    }
    drawSegmentLabels(slide, state, col, x, f);
    const delta = col.kind === "total" ? col.rawEnd : col.rawEnd - col.rawStart;
    const up = delta >= 0;
    if (col.kind === "total" || col.rawStart === 0 || state.stepTotals) {
      if (!up && f.catTop === undefined) catTop = Math.max(catTop, f.yOf(lo) + fs + 6);
      const width = Math.max(f.barW + 24, textWidth(fmt(delta), fs) + 8);
      let top = up ? f.yOf(hi) - fs - 6 : f.yOf(lo) + 2;
      // A level arrow's leg passing over this column lifts the label clear above it.
      for (const leg of legs)
        if (ci > leg.from && ci <= leg.to && leg.y > top - 1 && leg.y < top + fs + 5)
          top = up ? leg.y - fs - 6 : leg.y + 2;
      const left = Math.max(0, Math.min(x + f.barW / 2 - width / 2, state.widthPt - width));
      g.inkR = Math.max(g.inkR, left + (width + textWidth(fmt(delta), fs)) / 2);
      addLabel(
        slide,
        fmt(delta),
        {
          left,
          top,
          width,
          height: fs + 4,
        },
        { size: fs, color: INK, valign: up ? "Bottom" : "Top" },
      );
    }
  });
  cols.forEach((col, ci) => {
    addLabel(
      slide,
      col.label,
      {
        left: f.plotX + ci * f.slotW,
        top: catTop,
        width: f.slotW,
        height: fs * (1.2 * f.catLines + 0.4) + 4,
      },
      { size: catFont(state, fs, f.slotW), color: INK, valign: "Top" },
    );
  });
  return geom;
}

/** The horizontal leg each level arrow runs from its left column over the columns up to its right one. */
function levelLegs(state: WaterfallState, cols: Solved[], f: Frame) {
  return state.arrows.flatMap((a) => {
    const i = cols.findIndex((c) => c.label === a.from);
    const j = cols.findIndex((c) => c.label === a.to);
    if (a.kind === "total" || i < 0 || j < 0) return [];
    const from = Math.min(i, j);
    return [{ from, to: Math.max(i, j), y: f.yOf(cols[from]!.end) }];
  });
}

/** Difference arrows: think-cell's level bracket beside the columns, or its total bridge over them. */
function drawArrows(
  slide: Slide,
  state: WaterfallState,
  geom: ReturnType<typeof drawColumns>,
): void {
  const fs = fontSizeOf(state);
  const fmt = (v: number) =>
    fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", waterfallDecimals(state));
  const cols = [...geom.values()];
  let lastX = -Infinity;
  state.arrows.forEach((arrow, i) => {
    const from = geom.get(arrow.from);
    const to = geom.get(arrow.to);
    if (!from || !to) return;
    const delta = to.endVal - from.endVal;
    // think-cell's % of datasheet 100%: the from category's 100%= value, else its level.
    const of = state.columns.find((c) => c.label === arrow.from)?.hundred ?? Math.abs(from.endVal);
    const pct = of !== 0 ? Math.round((delta / of) * 100) : 0;
    const sign = delta > 0 ? "+" : "";
    const text = arrow.mode === "percent" ? `${sign}${pct}%` : `${sign}${fmt(delta)}`;
    if (arrow.kind !== "total") {
      const right = Math.max(from.x, to.x) + from.w;
      const half = pillWidth(text, fs) / 2;
      const ink = Math.max(from.inkR, to.inkR) + half + 3;
      const x = Math.max(right + 15, ink, lastX + 28);
      lastX = x;
      const ends = [from, to].map((g) => ({ x: g.x + g.w, y: g.endY }));
      addLevelArrow(slide, ends[0]!, ends[1]!, x, text, {
        color: INK,
        fontSize: fs,
      });
      return;
    }
    const [lo, hi] = [cols.indexOf(from), cols.indexOf(to)].sort((a, b) => a - b);
    const top = Math.min(...cols.slice(Math.max(0, lo! - 1), hi! + 1).map((g) => g.endY));
    const clear = fs + 10;
    const peakY = top - clear - 18 - i * 22;
    const a = { x: from.x + from.w / 2, y: from.endY - clear };
    const d = { x: to.x + to.w / 2, y: Math.max(to.endY - clear, peakY + 4) };
    addElbowArrow(slide, [a, { x: a.x, y: peakY }, { x: d.x, y: peakY }, d], text, {
      color: INK,
      fontSize: fs,
    });
  });
}

/** Legend entries flowed into rows that fit `width`. */
function legendLayout(state: WaterfallState, width: number) {
  const fs = fontSizeOf(state);
  const items = [
    ...state.series,
    { name: "Subtotal / Total", color: state.totalColor || "#2563EB" },
  ];
  let lx = 0;
  let row = 0;
  const placed = items.map((item) => {
    const lw = Math.min(textWidth(item.name, fs - 1) + 8, width - fs - 2);
    if (lx > 0 && lx + fs + 2 + lw > width) {
      lx = 0;
      row++;
    }
    const at = { ...item, x: lx, row, lw };
    lx += fs + 2 + lw + 14;
    return at;
  });
  return { placed, height: (row + 1) * (fs + 4) + 6 };
}

function drawLegend(slide: Slide, state: WaterfallState, left: number, width: number): void {
  const fs = fontSizeOf(state);
  for (const { x, row, lw, ...item } of legendLayout(state, width).placed) {
    const lx = left + x;
    const top = row * (fs + 4);
    const sw = slide.shapes.addGeometricShape("Rectangle", {
      left: lx,
      top: top + 3,
      width: fs - 2,
      height: fs - 2,
    });
    sw.fill.setSolidColor(item.color);
    sw.lineFormat.visible = false;
    addLabel(
      slide,
      item.name,
      { left: lx + fs + 2, top, width: lw, height: fs + 4 },
      { size: fs - 1, color: INK, align: "Left" },
    );
  }
}

/** Column `ci`'s left edge and the top and bottom of its visible bars, in values. */
function columnSpan(cols: Solved[], f: Frame, ci: number) {
  const col = cols[ci]!;
  return {
    x: f.plotX + ci * f.slotW + (f.slotW - f.barW) / 2,
    hi: Math.max(col.end, ...col.pieces.map((p) => p.hi)),
    lo: Math.min(col.end, ...col.pieces.map((p) => p.lo)),
  };
}

/** A category name's size: a word wider than its slot shrinks it, and it never wraps past three lines. */
function catSize(label: string, fs: number, slotW: number): number {
  const word = Math.max(...label.split(/\s+/).map((w) => textWidth(w, fs)));
  const floor = shrinkFloor(fs, 0.6);
  const start = Math.max(floor, Math.min(fs, (fs * (slotW - 4)) / word));
  return fitWrapped(label, start, slotW - 4, { maxLines: 3, floor }).size;
}

/** One size for every category name: the smallest any name needs. */
const catFont = (state: WaterfallState, fs: number, slotW: number) =>
  Math.min(fs, ...state.columns.map((c) => catSize(c.label, fs, slotW)));

function waterfallLayout(state: WaterfallState) {
  const fs = fontSizeOf(state);
  const raw = solve(state);
  const plotX = 4;
  const plotW = state.widthPt - 8;
  const legendH = showsLegend(state) ? legendLayout(state, plotW).height : 0;
  const onTop = state.categoryAxis === "top";
  const negRoom = raw.min < 0 ? fs + 6 : 0;
  const slotW = plotW / Math.max(1, raw.cols.length);
  const catLines = Math.min(
    3,
    Math.max(
      1,
      ...state.columns.map((c) => wrapLines(c.label, catFont(state, fs, slotW), slotW - 4)),
    ),
  );
  const catH = fs * (1.2 * catLines + 0.4) + 8;
  const plotY = legendH + (onTop ? catH : 0) + fs + 8;
  const barH = Math.max(60, state.heightPt - plotY - (onTop ? 4 : catH) - negRoom);
  const barW = slotW / (1 + GAP_WIDTH / 100);
  const sq = breakScale(state.valueBreak, raw, bandExtent(state.valueBreak, barW), barH);
  const cols = squashCols(raw.cols, sq);
  const min = sq.squash(raw.min);
  const max = sq.squash(raw.max);
  const yOf = (v: number) => plotY + ((max - v) / (max - min || 1)) * barH;
  const band = bandAt(state.valueBreak, sq, barW, yOf);
  const f: Frame = { plotX, plotY, plotW, barH, slotW, barW, yOf, band, catLines };
  if (onTop) f.catTop = legendH + 4;
  return { f, cols, min, max, series: nativeSeries(state, cols) };
}

/** Where a universal connector can attach: the top and bottom corners of each column. */
export function waterfallPoints(state: WaterfallState): ConnectPoint[] {
  const { f, cols } = waterfallLayout(state);
  return cols.flatMap((col, ci) => {
    const { x, hi, lo } = columnSpan(cols, f, ci);
    const pair = (id: string, label: string, v: number): ConnectPoint[] => [
      { id: `${col.label}|${id}|a`, label: `${col.label} · ${label} left`, x, y: f.yOf(v) },
      {
        id: `${col.label}|${id}|b`,
        label: `${col.label} · ${label} right`,
        x: x + f.barW,
        y: f.yOf(v),
      },
    ];
    return [...pair("top", "top", hi), ...pair("bottom", "bottom", lo)];
  });
}

/** A think-cell stacked waterfall: a native stacked column chart with a hidden base, labels and connectors on top. */
export function renderWaterfall(slide: Slide, state: WaterfallState): void {
  const { f, cols, min, max, series } = waterfallLayout(state);
  const { plotX, plotY, plotW, slotW, barH, yOf } = f;
  addNativeBars(
    slide,
    { left: plotX, top: plotY, width: plotW, height: barH },
    cols.map((c) => c.label),
    series.filter((s) => s.values.some((v) => v !== 0)),
    {
      type: "ColumnStacked",
      min,
      max,
      gapWidth: GAP_WIDTH,
    },
  );
  const base = slide.shapes.addLine("Straight", {
    left: plotX,
    top: yOf(0),
    width: plotW,
    height: 0,
  });
  base.lineFormat.color = INK;
  base.lineFormat.weight = 0.75;
  for (const label of state.categoryBreaks ?? []) {
    const ci = cols.findIndex((col) => col.label === label);
    if (ci > 0) drawCategoryBreak(slide, plotX + ci * slotW, yOf(0), INK);
  }
  drawArrows(slide, state, drawColumns(slide, state, cols, series, f));
  if (showsLegend(state)) drawLegend(slide, state, plotX, plotW);
}

const showsLegend = (state: WaterfallState) => state.showLegend ?? state.series.length > 1;

export const waterfallComponent: PptxComponent<WaterfallState> = {
  type: "reducto.waterfall",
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
      renderWaterfall(slide, state);
    }),
};
