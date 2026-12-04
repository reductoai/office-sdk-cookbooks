import type { PptxComponent } from "@reductoai/pptx/components";
import { addNativeBars, type Slide } from "./native-chart.ts";
import {
  chartFallback,
  type Datasheet,
  addLabel,
  fmtVal,
  textWidth,
  fitWrapped,
  wordFit,
} from "./shared.ts";

export type TornadoRow = {
  label: string;
  /** Left-extending value (for tornado: negative or magnitude of downside; for butterfly: Series A >= 0). */
  left: number;
  /** Right-extending value (for tornado: upside >= 0; for butterfly: Series B >= 0). */
  right: number;
};

export type TornadoState = {
  widthPt: number;
  heightPt: number;
  /** `"tornado"` = sensitivity swing around a center spine; `"butterfly"` = opposing comparison with centered labels. */
  mode: "tornado" | "butterfly";
  /** Sort rows descending by total swing (default true for tornado, false for butterfly). */
  sortBySwing?: boolean;
  /** Optional base-case label shown at the top of the zero spine (e.g. "Base EBITDA: $42M"). */
  baseLabel?: string;
  /** The base case: when set, each row's left and right are outcomes, drawn as swings from it and labelled as values. */
  base?: number;
  leftSeries: { name: string; color: string };
  rightSeries: { name: string; color: string };
  unitPrefix?: string;
  unitSuffix?: string;
  decimals?: number;
  rows: TornadoRow[];
  /** false: the datasheet runs factors along row 1; think-cell's bar charts run them down column A. */
  transposed?: boolean;
  datasheet?: Datasheet;
};

export const DEFAULT_TORNADO: TornadoState = {
  widthPt: 864,
  heightPt: 392,
  mode: "tornado",
  sortBySwing: true,
  baseLabel: "Base EBITDA: $42.0M",
  leftSeries: { name: "Downside (-10% driver)", color: "#B91C1C" },
  rightSeries: { name: "Upside (+10% driver)", color: "#1E3A5F" },
  unitPrefix: "$",
  unitSuffix: "M",
  decimals: 1,
  rows: [
    { label: "Enterprise ASP", left: -8.4, right: 9.2 },
    { label: "Net Dollar Retention", left: -6.8, right: 7.5 },
    { label: "Cloud Hosting Cost", left: -4.2, right: 3.9 },
    { label: "Sales Rep Ramp Time", left: -3.5, right: 2.8 },
    { label: "FX (EUR / USD)", left: -2.1, right: 2.3 },
    { label: "Support Headcount", left: -1.6, right: 1.4 },
  ],
};

const INK = "#000000";
const GAP_WIDTH = 45;
const LABEL_PAD = 4;

function spine(slide: Slide, x: number, top: number, height: number): void {
  const line = slide.shapes.addLine("Straight", { left: x, top, width: 0, height });
  line.lineFormat.color = INK;
  line.lineFormat.weight = 0.75;
}

/** Series name with a square marker, set flush toward the spine. */
function seriesHeader(
  slide: Slide,
  s: { name: string; color: string },
  x: number,
  top: number,
  side: "left" | "right",
  size: number,
  limit: number,
): void {
  const sq = size * 0.8;
  const markX = side === "left" ? x - sq : x;
  const mark = slide.shapes.addGeometricShape("Rectangle", {
    left: markX,
    top: top + (16 - sq) / 2,
    width: sq,
    height: sq,
  });
  mark.fill.setSolidColor(s.color);
  mark.lineFormat.visible = false;
  // The name runs from the marker to the frame edge (or `limit`), shrunk to stay on one line.
  const textW = Math.max(10, side === "left" ? markX - 4 : limit - (markX + sq + 4));
  const fit = Math.max(
    6,
    Math.min(size, (size * (textW - 2)) / Math.max(1, textWidth(s.name, size))),
  );
  addLabel(
    slide,
    s.name,
    side === "left"
      ? { left: markX - 4 - textW, top, width: textW, height: 16 }
      : { left: markX + sq + 4, top, width: textW, height: 16 },
    { size: fit, color: INK, align: side === "left" ? "Right" : "Left", wrap: false },
  );
}

/** A row name word-wrapped in its slot, shrunk until every line fits the slot height. */
function rowLabel(
  slide: Slide,
  text: string,
  left: number,
  width: number,
  cy: number,
  slotH: number,
  size: number,
  align: "Left" | "Center" | "Right",
): void {
  const start = Math.max(6, wordFit(text, width - 4, size));
  const { size: fs, height } = fitWrapped(text, start, width - 4, { height: slotH - 2 });
  const h = height + 4;
  addLabel(
    slide,
    text,
    { left, top: cy - h / 2, width, height: h },
    { size: fs, color: INK, align },
  );
}

type Geometry = { plotY: number; plotH: number; slotH: number; barH: number; fontSize: number };

function rowGeometry(H: number, headerH: number, n: number): Geometry {
  const plotY = headerH;
  const plotH = Math.max(60, H - headerH);
  const slotH = plotH / Math.max(1, n);
  const barH = slotH / (1 + GAP_WIDTH / 100);
  const fontSize = Math.max(9, Math.min(12, slotH * 0.3));
  return { plotY, plotH, slotH, barH, fontSize };
}

function sortedRows(state: TornadoState): TornadoRow[] {
  const rows = [...state.rows];
  if (state.sortBySwing ?? state.mode === "tornado") {
    rows.sort(
      (a, b) => Math.abs(b.left) + Math.abs(b.right) - (Math.abs(a.left) + Math.abs(a.right)),
    );
  }
  return rows;
}

const maxMagnitude = (rows: TornadoRow[]) =>
  Math.max(1e-9, ...rows.map((r) => Math.max(Math.abs(r.left), Math.abs(r.right))));

/** Tornado: one native stacked bar around a zero spine; labels at the bar ends and a swing column. */
export function renderTornado(slide: Slide, input: TornadoState): void {
  const W = input.widthPt;
  const fmt = (v: number) =>
    fmtVal(v, input.unitPrefix ?? "", input.unitSuffix ?? "", input.decimals);
  const base = input.base;
  // Outcomes around a base become swings; the labels still show the outcomes.
  const state =
    base === undefined
      ? input
      : {
          ...input,
          baseLabel: input.baseLabel ?? fmt(base),
          rows: input.rows.map((r) => ({ ...r, left: r.left - base, right: r.right - base })),
        };
  const rows = sortedRows(state);
  const endText = (v: number, side: "left" | "right") =>
    base !== undefined
      ? fmt(base + (side === "left" ? -1 : 1) * Math.abs(v))
      : v === 0
        ? fmt(0)
        : side === "left"
          ? fmt(-Math.abs(v))
          : `+${fmt(Math.abs(v))}`;
  const headerH = state.baseLabel ? 40 : 22;
  const g = rowGeometry(state.heightPt, headerH, rows.length);
  const valueSize = g.fontSize - 1;
  const valueRoom = valueSize * 4.2;
  // Row names get up to a third of the frame before they wrap.
  const longest = Math.max(0, ...rows.map((r) => textWidth(r.label, g.fontSize) + 8));
  const labelW = Math.min(200, Math.max(W * 0.22, Math.min(W * 0.33, longest)));
  const swingW = 70;
  const chartLeft = labelW + 8 + valueRoom;
  const chartRight = W - swingW - 8 - valueRoom;
  const halfW = Math.max(40, (chartRight - chartLeft) / 2);
  const zeroX = chartLeft + halfW;
  const maxMag = maxMagnitude(rows);

  addNativeBars(
    slide,
    { left: chartLeft, top: g.plotY, width: halfW * 2, height: g.plotH },
    rows.map((r) => r.label),
    [
      { ...state.leftSeries, values: rows.map((r) => -Math.abs(r.left)) },
      { ...state.rightSeries, values: rows.map((r) => Math.abs(r.right)) },
    ],
    { type: "BarStacked", min: -maxMag, max: maxMag, gapWidth: GAP_WIDTH, reverseCategories: true },
  );
  spine(slide, zeroX, g.plotY - 4, g.plotH + 4);

  const headTop = state.baseLabel ? 20 : 2;
  seriesHeader(slide, state.leftSeries, zeroX - 8, headTop, "left", valueSize, 0);
  seriesHeader(slide, state.rightSeries, zeroX + 8, headTop, "right", valueSize, W - swingW - 4);
  if (state.baseLabel) {
    const bw = Math.min(240, W);
    addLabel(
      slide,
      state.baseLabel,
      { left: Math.max(0, Math.min(zeroX - bw / 2, W - bw)), top: 0, width: bw, height: 16 },
      { size: valueSize, color: INK, bold: true },
    );
  }
  addLabel(
    slide,
    "Swing",
    { left: W - swingW, top: headTop, width: swingW, height: 16 },
    { size: valueSize, color: INK, bold: true, align: "Right" },
  );

  rows.forEach((r, i) => {
    const cy = g.plotY + (i + 0.5) * g.slotH;
    const box = (left: number, width: number) => ({ left, top: cy - 8, width, height: 16 });
    rowLabel(slide, r.label, 0, labelW, cy, g.slotH, g.fontSize, "Right");
    const lEnd = zeroX - (Math.abs(r.left) / maxMag) * halfW;
    const rEnd = zeroX + (Math.abs(r.right) / maxMag) * halfW;
    addLabel(slide, endText(r.left, "left"), box(lEnd - LABEL_PAD - valueRoom, valueRoom), {
      size: valueSize,
      color: INK,
      align: "Right",
    });
    addLabel(slide, endText(r.right, "right"), box(rEnd + LABEL_PAD, valueRoom), {
      size: valueSize,
      color: INK,
      align: "Left",
    });
    addLabel(slide, fmt(Math.abs(r.left) + Math.abs(r.right)), box(W - swingW, swingW), {
      size: valueSize,
      color: INK,
      align: "Right",
    });
  });
}

/** Butterfly: two native bar charts back to back, category labels in the gutter between them. */
export function renderButterfly(slide: Slide, state: TornadoState): void {
  const W = state.widthPt;
  const rows = sortedRows(state);
  const fmt = (v: number) =>
    fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", state.decimals);
  const g = rowGeometry(state.heightPt, 22, rows.length);
  const valueSize = g.fontSize - 1;
  const valueRoom = valueSize * 4.2;
  const gutterW = Math.min(180, W * 0.22);
  const halfW = Math.max(40, (W - gutterW) / 2 - valueRoom - LABEL_PAD);
  const leftAxisX = W / 2 - gutterW / 2;
  const rightAxisX = W / 2 + gutterW / 2;
  const maxMag = maxMagnitude(rows);
  const cats = rows.map((r) => r.label);

  addNativeBars(
    slide,
    { left: leftAxisX - halfW, top: g.plotY, width: halfW, height: g.plotH },
    cats,
    [{ ...state.leftSeries, values: rows.map((r) => Math.abs(r.left)) }],
    {
      type: "BarClustered",
      min: 0,
      max: maxMag,
      gapWidth: GAP_WIDTH,
      reverseCategories: true,
      reverseValues: true,
    },
  );
  addNativeBars(
    slide,
    { left: rightAxisX, top: g.plotY, width: halfW, height: g.plotH },
    cats,
    [{ ...state.rightSeries, values: rows.map((r) => Math.abs(r.right)) }],
    { type: "BarClustered", min: 0, max: maxMag, gapWidth: GAP_WIDTH, reverseCategories: true },
  );
  spine(slide, leftAxisX, g.plotY, g.plotH);
  spine(slide, rightAxisX, g.plotY, g.plotH);
  seriesHeader(slide, state.leftSeries, leftAxisX, 2, "left", valueSize, 0);
  seriesHeader(slide, state.rightSeries, rightAxisX, 2, "right", valueSize, W);

  rows.forEach((r, i) => {
    const cy = g.plotY + (i + 0.5) * g.slotH;
    const box = (left: number, width: number) => ({ left, top: cy - 8, width, height: 16 });
    rowLabel(slide, r.label, leftAxisX + 4, gutterW - 8, cy, g.slotH, g.fontSize, "Center");
    const lEnd = leftAxisX - (Math.abs(r.left) / maxMag) * halfW;
    const rEnd = rightAxisX + (Math.abs(r.right) / maxMag) * halfW;
    addLabel(slide, fmt(Math.abs(r.left)), box(lEnd - LABEL_PAD - valueRoom, valueRoom), {
      size: valueSize,
      color: INK,
      align: "Right",
    });
    addLabel(slide, fmt(Math.abs(r.right)), box(rEnd + LABEL_PAD, valueRoom), {
      size: valueSize,
      color: INK,
      align: "Left",
    });
  });
}

export const tornadoComponent: PptxComponent<TornadoState> = {
  type: "reducto.tornado",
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
      if (state.mode === "butterfly") renderButterfly(slide, state);
      else renderTornado(slide, state);
    }),
};
