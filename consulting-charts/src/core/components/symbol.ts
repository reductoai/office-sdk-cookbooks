import type { PptxComponent } from "@reductoai/pptx/components";
import { GLYPH, RATING, SPACE, STROKE, type Mark, type Pt, type Scene, frameMark, radians, rectAt } from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import * as z from "zod";
import { DEFAULT_FONT_SIZE, boxPoints, chartFallback, type ConnectPoint } from "./shared.ts";

export const SymbolKind = z.enum(["harvey", "check"]);
export type SymbolKind = z.infer<typeof SymbolKind>;

/** A checkbox: a tick, a cross, or an empty box. */
export const CheckMark = z.enum(["check", "cross", "empty"]);
export type CheckMark = z.infer<typeof CheckMark>;

/** A standalone Harvey ball or checkbox element. */
export const SymbolState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  kind: SymbolKind,
  /** The Harvey ball's filled share, 0 to 1, in quarter steps. */
  fill: z.number().min(0).max(1),
  mark: CheckMark,
  /** The Harvey ball's fill and outline. */
  color: z.string(),
  /** The symbol's diameter, set by the font size; the frame never scales it. */
  sizePt: z.number().optional(),
});
export type SymbolState = z.infer<typeof SymbolState>;

/** A standalone symbol's default diameter: one symbol (SPACE.symbol em) of the default text. */
const DEFAULT_SYMBOL = SPACE.symbol * DEFAULT_FONT_SIZE;
export const SYMBOL_SIZE = { harvey: DEFAULT_SYMBOL, check: DEFAULT_SYMBOL };

/** Harvey ball glyphs from empty to full, a quarter apart. */
export const HARVEY_GLYPHS = ["○", "◔", "◑", "◕", "●"] as const;
export const QUARTERS = HARVEY_GLYPHS.length - 1;

export const DEFAULT_HARVEY_BALL: SymbolState = {
  widthPt: 18,
  heightPt: 18,
  kind: "harvey",
  fill: 0.5,
  mark: "check",
  color: "#000000",
};

export const DEFAULT_CHECKBOX: SymbolState = { ...DEFAULT_HARVEY_BALL, kind: "check" };

/**
 * A Harvey ball of diameter `d` centred on `c`: an outlined circle, solid when full, under a wedge from 12 o'clock
 * for a partial fill.
 */
export function harveyMarks(c: Pt, d: number, fraction: number, color: string, key?: string): Mark[] {
  const f = Math.max(0, Math.min(1, Number.isFinite(fraction) ? fraction : 0));
  const stroke = { color, weight: STROKE.axis };
  const full = f >= 1;
  const marks: Mark[] = [{ kind: "disc", role: "harvey", key, disc: { ...c, r: d / 2 }, fill: full ? color : "", stroke }];
  // DrawingML pie angles: 0 is 3 o'clock, clockwise; 270 is 12 o'clock.
  if (f > 0 && !full)
    marks.push({
      kind: "rect",
      role: "harvey",
      key,
      rect: rectAt(c.x - d / 2, c.y - d / 2, d, d),
      preset: "Pie",
      adjustments: [270, (270 + f * 360) % 360],
      fill: color,
      stroke,
    });
  return marks;
}

/** A checkbox of side `d` centred on `c`: a tick (true), a cross (false) or empty (null). */
export function checkMarks(c: Pt, d: number, on: boolean | null, color: string, key?: string): Mark[] {
  const stroke = { color, weight: STROKE.axis };
  const at = (p: Pt) => ({ x: c.x - d / 2 + p.x * d, y: c.y - d / 2 + p.y * d });
  const box: Mark = { kind: "rect", role: "checkbox", key, rect: rectAt(c.x - d / 2, c.y - d / 2, d, d), stroke };
  if (on === null) return [box];
  const glyph = on ? [GLYPH.tick] : GLYPH.cross;
  return [box, ...glyph.map((g): Mark => ({ kind: "path", role: "checkbox", key, points: g.map(at), stroke: { color, weight: STROKE.trend } }))];
}

/** A bare check mark in a square of side `d` centred on `c`, with no box. */
export function tickMarks(c: Pt, d: number, color: string, key?: string): Mark[] {
  const points = GLYPH.tick.map((p) => ({ x: c.x - d / 2 + p.x * d, y: c.y - d / 2 + p.y * d }));
  return [{ kind: "path", role: "tick", key, points, stroke: { color, weight: STROKE.heavy } }];
}

export type Rating = keyof typeof RATING;

/** A rating's block arrow, turned to its direction and sized so it stays inside a square of side `d` centred on `c`. */
export function ratingMarks(c: Pt, d: number, rating: Rating, key?: string): Mark[] {
  const { color, angle } = RATING[rating];
  const [cos, sin] = [Math.cos(radians(angle)), Math.sin(radians(angle))];
  const turned = GLYPH.arrow.map((p) => ({ x: (p.x - 0.5) * cos - (p.y - 0.5) * sin, y: (p.x - 0.5) * sin + (p.y - 0.5) * cos }));
  const span = Math.max(...turned.map((p) => Math.abs(p.x)), ...turned.map((p) => Math.abs(p.y)));
  const k = d / 2 / span;
  return [{ kind: "path", role: "rating", key, points: turned.map((p) => ({ x: c.x + p.x * k, y: c.y + p.y * k })), fill: color }];
}

const ON: Record<CheckMark, boolean | null> = { check: true, cross: false, empty: null };

export function symbolScene(state: SymbolState): Scene {
  const c = { x: state.widthPt / 2, y: state.heightPt / 2 };
  const d = state.sizePt ?? SYMBOL_SIZE[state.kind];
  const marks =
    state.kind === "check" ? checkMarks(c, d, ON[state.mark] ?? null, state.color) : harveyMarks(c, d, state.fill, state.color);
  return { width: state.widthPt, height: state.heightPt, marks: [frameMark(state.widthPt, state.heightPt), ...marks], dropped: [] };
}

/** A symbol's connect points: the box of the drawn symbol, which sits centred in its frame at its own size. */
export function symbolPoints(state: SymbolState): ConnectPoint[] {
  const d = state.sizePt ?? SYMBOL_SIZE[state.kind];
  const x0 = (state.widthPt - d) / 2;
  const y0 = (state.heightPt - d) / 2;
  return boxPoints(d, d).map((p) => ({ ...p, x: x0 + p.x, y: y0 + p.y }));
}

export const symbolComponent: PptxComponent<SymbolState> = {
  type: "reducto.symbol",
  fallback: (state) => chartFallback(state, (slide) => emit(symbolScene(state), slide)),
};

const MARKS: CheckMark[] = ["check", "cross", "empty"];

/** Double-click on a symbol: a Harvey ball fills a quarter more and wraps; a checkbox steps its mark. */
export function cycleSymbol(state: SymbolState, step = 1): SymbolState {
  if (state.kind === "harvey") {
    const n = HARVEY_GLYPHS.length;
    const q = (((Math.round(state.fill * QUARTERS) + step) % n) + n) % n;
    return { ...state, fill: q / QUARTERS };
  }
  const i = MARKS.indexOf(state.mark);
  return { ...state, mark: MARKS[(((i + step) % MARKS.length) + MARKS.length) % MARKS.length]! };
}
