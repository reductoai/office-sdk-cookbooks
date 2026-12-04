import type { Slide } from "./native-chart.ts";
import { type Pt, addSegment } from "./shared.ts";

/** Maps a point drawn in column space onto the slide; a bar chart turns the column frame on its side. */
export type PointMap = (p: Pt) => Pt;

const IDENTITY: PointMap = (p) => p;

/** A think-cell value axis break: the range from..to is cut out of every segment that spans it. */
export type ValueBreak = { from: number; to: number; style?: "straight" | "wiggle" };

/** Maps raw values onto the drawn scale; `gap` is the squashed size of the break range. */
export type Squash = { squash: (v: number) => number; gap: number; from: number };

/** Where the band sits at a bar, in points. */
export type Band = {
  top: number;
  bottom: number;
  mid: number;
  rise: number;
  style: "straight" | "wiggle";
};

const THICK = 4.5;
const SLOPE = 0.27;
const PAD = 3;
const WIGGLE_AMP = 2;
const WIGGLE_HALF = 6;

export const NO_SQUASH: Squash = { squash: (v) => v, gap: 0, from: 0 };

/** The vertical room a band needs at a bar of this width. */
export function bandExtent(brk: ValueBreak | null | undefined, barW: number): number {
  const rise = brk?.style === "wiggle" ? WIGGLE_AMP * 2 : barW * SLOPE;
  return rise + THICK + PAD * 2;
}

/** Shrinks the break range to the gap the band needs, like think-cell's default break extent. */
export function breakScale(
  brk: ValueBreak | null | undefined,
  span: { min: number; max: number },
  bandPt: number,
  availPt: number,
): Squash {
  if (!brk || !(brk.to > brk.from) || brk.from < 0 || brk.to >= span.max) return NO_SQUASH;
  const cut = brk.to - brk.from;
  const rest = span.max - span.min - cut;
  const gap = (bandPt * rest) / Math.max(bandPt + 1, availPt - bandPt);
  const squash = (v: number) => {
    if (v <= brk.from) return v;
    if (v >= brk.to) return v - cut + gap;
    return brk.from + ((v - brk.from) / cut) * gap;
  };
  return { squash, gap, from: brk.from };
}

/** The band for a scale, given the value-to-y map; null when nothing is cut. */
export function bandAt(
  brk: ValueBreak | null | undefined,
  sq: Squash,
  barW: number,
  yOf: (v: number) => number,
): Band | null {
  if (!brk || sq.gap <= 0) return null;
  const extent = bandExtent(brk, barW);
  const mid = yOf(sq.from + sq.gap / 2);
  const style = brk.style ?? "straight";
  const rise = style === "wiggle" ? 0 : barW * SLOPE;
  return { top: mid - extent / 2, bottom: mid + extent / 2, mid, rise, style };
}

/** The part of a band-split segment above the band (as think-cell does) unless it is too short for a label. */
export function clearOfBand(
  band: Band | null,
  yTop: number,
  yBot: number,
  minH = 14,
): { yTop: number; yBot: number } {
  if (!band || yTop >= band.top || yBot <= band.bottom) return { yTop, yBot };
  return band.top - yTop >= minH ? { yTop, yBot: band.top } : { yTop: band.bottom, yBot };
}

type Path = { to(kind: "Line", x: number, y: number): void; curve(pts: number[]): void };

function addWave(fb: Path, x0: number, x1: number, y: number, phase: number): void {
  const n = Math.max(2, Math.round(Math.abs(x1 - x0) / WIGGLE_HALF));
  const step = (x1 - x0) / n;
  const k = (WIGGLE_AMP * 4) / 3;
  for (let i = 0; i < n; i++) {
    const xa = x0 + i * step;
    const dy = (i + phase) % 2 === 0 ? -k : k;
    fb.curve([xa + step / 3, y + dy, xa + (2 * step) / 3, y + dy, xa + step, y]);
  }
}

/** A background-coloured band across one bar: straight rises left to right, wiggle runs level. */
export function drawBreakBand(
  slide: Slide,
  band: Band,
  x: number,
  w: number,
  map: PointMap = IDENTITY,
): void {
  const x0 = x - 1;
  const x1 = x + w + 1;
  const top = band.mid - THICK / 2;
  const start = (sx: number, sy: number) => {
    const p = map({ x: sx, y: sy });
    const fb = slide.shapes.buildFreeform("Corner", p.x, p.y);
    const path: Path = {
      to: (kind, px, py) => {
        const q = map({ x: px, y: py });
        fb.addNodes(kind, "Corner", q.x, q.y);
      },
      curve: (pts) => {
        const m = [0, 2, 4].map((i) => map({ x: pts[i]!, y: pts[i + 1]! }));
        fb.addNodes("Curve", "Corner", m[0]!.x, m[0]!.y, m[1]!.x, m[1]!.y, m[2]!.x, m[2]!.y);
      },
    };
    return { fb, path };
  };
  let built: ReturnType<typeof start>;
  if (band.style === "wiggle") {
    const n = Math.max(2, Math.round((x1 - x0) / WIGGLE_HALF));
    built = start(x0, top);
    addWave(built.path, x0, x1, top, 0);
    built.path.to("Line", x1, top + THICK);
    addWave(built.path, x1, x0, top + THICK, (n - 1) % 2);
  } else {
    const yL = top + band.rise / 2;
    const yR = top - band.rise / 2;
    built = start(x0, yL);
    built.path.to("Line", x1, yR);
    built.path.to("Line", x1, yR + THICK);
    built.path.to("Line", x0, yL + THICK);
  }
  const fb = built.fb;
  fb.closeFigure();
  const shape = fb.convertToShape();
  shape.fill.setSolidColor("#FFFFFF");
  shape.lineFormat.visible = false;
}

/** A category axis break at `cx`: the baseline is cut and two slashes mark the skipped categories. */
export function drawCategoryBreak(
  slide: Slide,
  cx: number,
  y: number,
  color: string,
  map: PointMap = IDENTITY,
): void {
  const a = map({ x: cx - 3.5, y: y - 1 });
  const b = map({ x: cx + 3.5, y: y + 1 });
  const gap = slide.shapes.addGeometricShape("Rectangle", {
    left: Math.min(a.x, b.x),
    top: Math.min(a.y, b.y),
    width: Math.abs(b.x - a.x),
    height: Math.abs(b.y - a.y),
  });
  gap.fill.setSolidColor("#FFFFFF");
  gap.lineFormat.visible = false;
  for (const dx of [-2.25, 2.25]) {
    const slash = addSegment(
      slide,
      map({ x: cx + dx - 1.5, y: y + 5 }),
      map({ x: cx + dx + 1.5, y: y - 5 }),
    );
    slash.lineFormat.color = color;
    slash.lineFormat.weight = 0.9;
  }
}
