import type { Slide } from "@reductoai/pptx/officejs";
import { type Pt, THEME_FONT, addLabel, addSegment, textWidth } from "./shared.ts";

/** Returns a clean axis ceiling >= `val` using 1 / 2 / 2.5 / 5 × 10^k steps. */
export function niceCeiling(val: number): number {
  if (val <= 0 || !Number.isFinite(val)) return 10;
  const mag = 10 ** Math.floor(Math.log10(val));
  const norm = val / mag;
  const step = norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 5 ? 5 : 10;
  return Math.ceil(val / (step * mag * 0.2)) * (step * mag * 0.2);
}

/** The width `addPillLabel` gives a pill for `text`. */
/** An arrow pill's height for its label size. */
export const pillHeight = (fontSize: number) => Math.max(18, fontSize * 1.4 + 6);

export function pillWidth(text: string, fontSize = 9): number {
  return Math.max(Math.min(42, (42 * fontSize) / 9), textWidth(text, fontSize) * 1.08 + 14);
}

export type CaptionSide = "above" | "right";

/** An arrow caption, above a pill on a column chart or right of it on a bar chart. */
function addCaption(
  slide: Slide,
  caption: string,
  pill: Pt & { w: number },
  side: CaptionSide,
  color: string,
  fontSize: number,
) {
  const h = fontSize * 1.3;
  const w = Math.max(72, textWidth(caption, fontSize) + 6);
  const box =
    side === "right"
      ? { left: pill.x + pill.w / 2 + 3, top: pill.y - h / 2, width: w, height: h }
      : {
          left: pill.x - w / 2,
          top: pill.y - pillHeight(fontSize) / 2 - 1 - h,
          width: w,
          height: h,
        };
  addLabel(slide, caption, box, {
    size: fontSize - 0.5,
    color,
    bold: true,
    align: side === "right" ? "Left" : "Center",
    valign: side === "right" ? "Middle" : "Bottom",
  });
}

/** Crisp white oval pill used for think-cell CAGR and Delta annotations. */
export function addPillLabel(
  slide: Slide,
  text: string,
  cx: number,
  cy: number,
  opts: {
    width?: number;
    height?: number;
    fontSize?: number;
    borderColor?: string;
    textColor?: string;
    fillColor?: string;
  } = {},
) {
  const fontSize = opts.fontSize ?? 9;
  const w = opts.width ?? pillWidth(text, fontSize);
  const h = opts.height ?? pillHeight(fontSize);
  const pill = slide.shapes.addGeometricShape("Ellipse", {
    left: cx - w / 2,
    top: cy - h / 2,
    width: w,
    height: h,
  });
  pill.fill.setSolidColor(opts.fillColor ?? "#FFFFFF");
  pill.lineFormat.color = opts.borderColor ?? "#0F172A";
  pill.lineFormat.weight = 0.75;
  const tf = pill.textFrame;
  tf.leftMargin = 2;
  tf.rightMargin = 2;
  tf.topMargin = 0;
  tf.bottomMargin = 0;
  tf.wordWrap = false;
  tf.verticalAlignment = "Middle";
  tf.textRange.text = text;
  tf.textRange.paragraphFormat.horizontalAlignment = "Center";
  Object.assign(tf.textRange.font, {
    name: THEME_FONT,
    size: fontSize,
    bold: true,
    color: opts.textColor ?? "#000000",
  });
  return pill;
}

/**
 * Draws a think-cell slanted CAGR arrow from `(x1, y1)` to `(x2, y2)` with a centered oval pill
 * and optional caption (default `"CAGR"`) above the pill.
 */
export function addCagrArrow(
  slide: Slide,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  pillText: string,
  opts: { caption?: string; captionSide?: CaptionSide; color?: string; fontSize?: number } = {},
) {
  const color = opts.color ?? "#0F172A";
  const fontSize = opts.fontSize ?? 9;
  const minX = Math.min(x1, x2);
  const minY = Math.min(y1, y2);
  const w = Math.max(1, Math.abs(x2 - x1));
  const h = Math.abs(y2 - y1);

  const line = slide.shapes.addLine("Straight", {
    left: minX,
    top: minY,
    width: w,
    height: h,
  });
  // PowerPoint draws Straight lines top-left -> bottom-right by default; flip vertically if rising.
  const rising = (x2 >= x1 && y2 < y1) || (x2 < x1 && y2 > y1);
  if (rising) line.flip("Vertical");
  line.lineFormat.color = color;
  line.lineFormat.weight = 2.25;

  const arrowAtEnd = x2 >= x1;
  if (arrowAtEnd) {
    line.lineFormat.endArrowheadStyle = "Triangle";
    line.lineFormat.endArrowheadLength = "Medium";
    line.lineFormat.endArrowheadWidth = "Medium";
  } else {
    line.lineFormat.beginArrowheadStyle = "Triangle";
    line.lineFormat.beginArrowheadLength = "Medium";
    line.lineFormat.beginArrowheadWidth = "Medium";
  }

  const mx = (x1 + x2) / 2;
  // think-cell seats the pill just above a level arrow; a sloped or vertical one runs through it.
  const my = y1 === y2 ? y1 - 4 - pillHeight(fontSize) / 2 : (y1 + y2) / 2;
  addPillLabel(slide, pillText, mx, my, { borderColor: color, textColor: color, fontSize });
  if (opts.caption) {
    const pill = { x: mx, y: my, w: pillWidth(pillText, fontSize) };
    addCaption(slide, opts.caption, pill, opts.captionSide ?? "above", color, fontSize);
  }
}

/**
 * A think-cell difference arrow along `a → b → c → d`: a stem from the source, a bridge with an oval pill
 * at its middle, then a stem with an arrowhead onto the target. Each leg runs along one axis.
 */
export function addElbowArrow(
  slide: Slide,
  path: [Pt, Pt, Pt, Pt],
  pillText: string,
  opts: { caption?: string; captionSide?: CaptionSide; color?: string; fontSize?: number } = {},
) {
  const color = opts.color ?? "#0F172A";
  const fontSize = opts.fontSize ?? 9;
  const [a, b, c, d] = path;
  const legs: [Pt, Pt, boolean][] = [
    [a, b, false],
    [b, c, false],
    [c, d, true],
  ];
  for (const [p, q, arrow] of legs) {
    if (!arrow && Math.hypot(q.x - p.x, q.y - p.y) < 0.5) continue;
    const line = addSegment(slide, p, q, { arrow });
    line.lineFormat.color = color;
    line.lineFormat.weight = 1;
  }
  const mid = { x: (b.x + c.x) / 2, y: (b.y + c.y) / 2 };
  addPillLabel(slide, pillText, mid.x, mid.y, { borderColor: color, textColor: color, fontSize });
  if (opts.caption) {
    const pill = { ...mid, w: pillWidth(pillText, fontSize) };
    addCaption(slide, opts.caption, pill, opts.captionSide ?? "above", color, fontSize);
  }
}

/** think-cell's level difference arrow: thin legs out from both levels and a 2.25pt arrow between them at `x`. */
export function addLevelArrow(
  slide: Slide,
  from: { x: number; y: number },
  to: { x: number; y: number },
  x: number,
  pillText: string,
  opts: { color?: string; fontSize?: number } = {},
) {
  const color = opts.color ?? "#0F172A";
  for (const p of [from, to]) {
    const leg = addSegment(slide, p, { x: x + 3, y: p.y }, { arrow: false });
    leg.lineFormat.color = color;
    leg.lineFormat.weight = 0.5;
  }
  const shaft = addSegment(slide, { x, y: from.y }, { x, y: to.y }, { arrow: true });
  shaft.lineFormat.color = color;
  shaft.lineFormat.weight = 2.25;
  const pill = { borderColor: color, textColor: color, fontSize: opts.fontSize ?? 9 };
  addPillLabel(slide, pillText, x, (from.y + to.y) / 2, pill);
}

/** A column chart's stepped difference arrow: up from `(x1, y1)` to `peakY`, across, and down onto `(x2, y2)`. */
export function addStepDiffArrow(
  slide: Slide,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  peakY: number,
  pillText: string,
  opts: { caption?: string; color?: string; fontSize?: number } = {},
) {
  const a = { x: x1, y: Math.max(y1, peakY) };
  const d = { x: x2, y: Math.max(y2, peakY + 4) };
  addElbowArrow(slide, [a, { x: x1, y: peakY }, { x: x2, y: peakY }, d], pillText, opts);
}

/**
 * Draws a native PowerPoint vector Harvey Ball (`0`, `0.25`, `0.5`, `0.75`, `1`, or any `0..1` fraction)
 * centered at `(cx, cy)` with the given `diameter` in points.
 */
export function addHarveyBall(
  slide: Slide,
  cx: number,
  cy: number,
  diameter: number,
  fraction: number,
  opts: {
    fillColor?: string;
    emptyColor?: string;
    borderColor?: string;
    borderWeight?: number;
  } = {},
) {
  const f = Math.max(0, Math.min(1, Number.isFinite(fraction) ? fraction : 0));
  const fillColor = opts.fillColor ?? "#000000";
  const borderColor = opts.borderColor ?? fillColor;
  const borderWeight = opts.borderWeight ?? 0.75;
  const box = {
    left: cx - diameter / 2,
    top: cy - diameter / 2,
    width: diameter,
    height: diameter,
  };

  // think-cell: an outlined ellipse, filled only at full, under a wedge for partial fills.
  const bg = slide.shapes.addGeometricShape("Ellipse", box);
  if (f >= 0.999) bg.fill.setSolidColor(fillColor);
  else if (opts.emptyColor) bg.fill.setSolidColor(opts.emptyColor);
  else bg.fill.clear();
  bg.lineFormat.color = borderColor;
  bg.lineFormat.weight = borderWeight;

  if (f > 0.001 && f < 0.999) {
    const wedge = slide.shapes.addGeometricShape("Pie", box);
    wedge.fill.setSolidColor(fillColor);
    wedge.lineFormat.color = borderColor;
    wedge.lineFormat.weight = borderWeight;
    // 12 o'clock is 270 deg in DrawingML (0 deg = 3 o'clock, increasing clockwise).
    wedge.adjustments.set(0, 270);
    wedge.adjustments.set(1, (270 + f * 360) % 360);
  }
}

/** A legend entry; `line` draws a short stroke for a line series instead of a square. */
export type LegendItem = { name: string; color: string; line?: boolean };

function addSwatch(slide: Slide, item: LegendItem, x: number, cy: number, size: number): void {
  if (item.line) {
    const ln = slide.shapes.addLine("Straight", {
      left: x - 1,
      top: cy,
      width: size + 2,
      height: 0,
    });
    ln.lineFormat.color = item.color;
    ln.lineFormat.weight = 2;
    return;
  }
  const sq = slide.shapes.addGeometricShape("Rectangle", {
    left: x,
    top: cy - size / 2,
    width: size,
    height: size,
  });
  sq.fill.setSolidColor(item.color);
  sq.lineFormat.visible = false;
}

type LegendOpts = {
  layout?: "row" | "grid2";
  fontSize?: number;
  color?: string;
  swatchSize?: number;
};

type LegendCell = { item: LegendItem; x: number; y: number; width: number; height: number };

/** Lines a label wraps to at `width`, breaking at spaces like PowerPoint's word wrap. */
function wrappedLines(text: string, width: number, size: number): number {
  const em = textWidth(" ", size);
  let lines = 1;
  let used = 0;
  for (const word of text.split(/\s+/).filter(Boolean)) {
    const w = textWidth(word, size);
    const next = used === 0 ? w : used + em + w;
    if (used > 0 && next > width) {
      lines++;
      used = w;
    } else used = next;
  }
  return lines;
}

/** Places each legend entry; a grid row grows to its tallest wrapped label. */
function legendCells(items: LegendItem[], width: number, opts: LegendOpts) {
  const fontSize = opts.fontSize ?? 8.5;
  const swatch = opts.swatchSize ?? 9;
  const rowH = Math.max(13, fontSize + 5);
  const lineH = fontSize * 1.2;
  const cells: LegendCell[] = [];
  if (opts.layout === "grid2" && items.length >= 2) {
    const colW = width / 2;
    const labelW = colW - swatch - 10;
    let y = 0;
    for (let i = 0; i < items.length; i += 2) {
      const pair = items.slice(i, i + 2);
      const lines = Math.max(...pair.map((it) => wrappedLines(it.name, labelW - 2, fontSize)));
      const h = Math.max(rowH, rowH + (lines - 1) * lineH);
      pair.forEach((item, col) => cells.push({ item, x: col * colW, y, width: labelW, height: h }));
      y += h;
    }
    return { cells, height: y, rowH };
  }
  let lx = 0;
  let ly = 0;
  for (const item of items) {
    const labelW = Math.max(44, textWidth(item.name, fontSize) + 8);
    const itemW = swatch + 5 + labelW + 10;
    if (lx > 0 && lx + itemW > width) {
      lx = 0;
      ly += rowH;
    }
    cells.push({ item, x: lx, y: ly, width: labelW, height: rowH });
    lx += itemW;
  }
  return { cells, height: ly + rowH, rowH };
}

/** The height `addManagedLegend` will take for these entries in `width`. */
export function managedLegendHeight(items: LegendItem[], width: number, opts: LegendOpts = {}) {
  return items.length === 0 ? 0 : legendCells(items, width, opts).height;
}

/** Draws a think-cell managed legend either in a single horizontal flow or a clean 2-column grid. */
export function addManagedLegend(
  slide: Slide,
  items: LegendItem[],
  box: { left: number; top: number; width: number },
  opts: LegendOpts = {},
): number {
  if (items.length === 0) return 0;
  const fontSize = opts.fontSize ?? 8.5;
  const textColor = opts.color ?? "#000000";
  const swatch = opts.swatchSize ?? 9;
  const { cells, height, rowH } = legendCells(items, box.width, opts);
  for (const cell of cells) {
    const x = box.left + cell.x;
    const y = box.top + cell.y;
    addSwatch(slide, cell.item, x, y + rowH / 2, swatch);
    addLabel(
      slide,
      cell.item.name,
      { left: x + swatch + 5, top: y, width: cell.width, height: cell.height },
      {
        size: fontSize,
        color: textColor,
        align: "Left",
        valign: cell.height > rowH ? "Top" : "Middle",
      },
    );
  }
  return height;
}

/** Draws a dashed horizontal target/average reference line across the plot area. */
export function addValueLine(
  slide: Slide,
  x1: number,
  x2: number,
  y: number,
  label: string,
  opts: { color?: string; fontSize?: number } = {},
) {
  const color = opts.color ?? "#475569";
  const line = slide.shapes.addLine("Straight", {
    left: x1,
    top: y,
    width: Math.max(1, x2 - x1),
    height: 0,
  });
  line.lineFormat.color = color;
  line.lineFormat.weight = 1;
  line.lineFormat.presetDash = "dash";

  if (label) {
    addLabel(
      slide,
      label,
      { left: x2 - 96, top: y - 14, width: 96, height: 13 },
      { size: opts.fontSize ?? 8, color, bold: true, align: "Right", valign: "Bottom" },
    );
  }
}

/** A think-cell checkbox: a square with a green tick (true), a red cross (false) or nothing (null). */
/** Wingdings tick and cross, as think-cell writes them into the checkbox's own text run. */
export const CHECK_GLYPH = { on: "\uF0FC", off: "\uF0FB" } as const;

export function addCheckbox(
  slide: Slide,
  cx: number,
  cy: number,
  size: number,
  on: boolean | null,
  opts: { color?: string } = {},
): void {
  const ink = opts.color ?? "#000000";
  const box = slide.shapes.addGeometricShape("Rectangle", {
    left: cx - size / 2,
    top: cy - size / 2,
    width: size,
    height: size,
  });
  box.fill.clear();
  box.lineFormat.color = ink;
  box.lineFormat.weight = 0.75;
  if (on === null) return;
  const tf = box.textFrame;
  tf.leftMargin = 0;
  tf.rightMargin = 0;
  tf.topMargin = 0;
  tf.bottomMargin = 0;
  tf.wordWrap = false;
  tf.verticalAlignment = "Middle";
  tf.textRange.text = on ? CHECK_GLYPH.on : CHECK_GLYPH.off;
  tf.textRange.paragraphFormat.horizontalAlignment = "Center";
  // think-cell sizes the glyph at 1867/1488 of the box: 18.67 pt in a 14.88 pt box.
  Object.assign(tf.textRange.font, {
    name: "Wingdings",
    size: size * 1.255,
    color: ink,
    bold: false,
  });
}
