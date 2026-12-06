import type { PptxComponent } from "@reductoai/pptx/components";
import {
  COLORS,
  MIN_FONT,
  OFFICE,
  SPACE,
  STROKE,
  type Dropped,
  type Mark,
  type Scene,
  boxText,
  em,
  frameMark,
  largestSize,
  line,
  lineWidth,
  measure,
  SLACK,
  offsets,
  rectAt,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import type { Slide } from "../chart/native.ts";
import * as z from "zod";
import { chartFallback, Datasheet } from "./shared.ts";

/** A chapter line; level 0 is a chapter, 1 a subchapter, 2 a sub-subchapter. */
export const AgendaChapter = z.strictObject({
  title: z.string(),
  level: z.number(),
  /** Split Agenda: this chapter opens a separate agenda, as for an appendix. */
  split: z.boolean().optional(),
  /** Crossed eye: left out of every agenda but its own slide's. */
  hidden: z.boolean().optional(),
});
export type AgendaChapter = z.infer<typeof AgendaChapter>;

export const AgendaStyle = z.enum(["boxed", "flat", "plain"]);
export type AgendaStyle = z.infer<typeof AgendaStyle>;

export const AgendaState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  chapters: z.array(AgendaChapter),
  /** The chapter this agenda slide opens; null shows a plain table of contents. */
  current: z.string().nullable(),
  /** On a table of contents (no current chapter), which split part it lists; 0 by default. */
  part: z.number().optional(),
  /** Agenda copies with the same id share one chapter list. */
  agendaId: z.string(),
  highlightColor: z.string(),
  fillColor: z.string(),
  /** Label font size in points (the master's 28pt body size by default). */
  fontSize: z.number().optional(),
  /** The master's level-1 bullet before each label; true by default. */
  bullets: z.boolean().optional(),
  /** The list's width in points, or "fit" for as wide as its longest label; the frame's width by default. */
  listWidth: z.union([z.number().positive(), z.literal("fit")]).optional(),
  /** The agenda style: filled bars, a bar on the current chapter only, or text only. */
  style: AgendaStyle.optional(),
  datasheet: Datasheet.optional(),
});
export type AgendaState = z.infer<typeof AgendaState>;

export const DEFAULT_AGENDA: AgendaState = {
  widthPt: 864,
  heightPt: 392,
  agendaId: "agenda",
  current: null,
  highlightColor: "#A61C1C",
  // Office theme bg2, the agenda fill.
  fillColor: "#E7E6E6",
  chapters: [
    { title: "Executive summary", level: 0 },
    { title: "Market", level: 0 },
    { title: "Market growth", level: 1 },
    { title: "Market structure", level: 1 },
    { title: "Delivery plan", level: 0 },
    { title: "Financials", level: 0 },
    { title: "P&L bridge", level: 1 },
    { title: "Sensitivities", level: 1 },
    { title: "Competitive position", level: 0 },
    { title: "Benchmark", level: 1 },
    { title: "Portfolio priorities", level: 1 },
    { title: "Next steps", level: 0 },
  ],
};

const MAX_LEVEL = 2;

type Line = AgendaChapter & { index: number; parent: number; on: boolean };

/** Each chapter's parent index, from the levels above it; -1 at the top. */
function parents(chapters: AgendaChapter[]): number[] {
  const stack: number[] = [];
  return chapters.map((c, i) => {
    while (stack.length > 0 && chapters[stack[stack.length - 1]!]!.level >= c.level) stack.pop();
    const parent = stack[stack.length - 1] ?? -1;
    stack.push(i);
    return parent;
  });
}

/**
 * The lines on one agenda slide: the current chapter and its ancestors are highlighted, and
 * subchapters show only under a highlighted chapter; the others collapse.
 */
export function agendaLines(state: AgendaState): Line[] {
  const chapters = state.chapters.map((c) => ({
    ...c,
    level: Math.max(0, Math.min(MAX_LEVEL, Math.round(c.level))),
  }));
  const parent = parents(chapters);
  const path = new Set<number>();
  for (let i = chapters.findIndex((c) => c.title === state.current); i >= 0; i = parent[i]!)
    path.add(i);
  const toc = path.size === 0;
  let k = 0;
  const partOf = chapters.map((c, i) => (k += c.split && i > 0 ? 1 : 0));
  const cur = chapters.findIndex((c) => c.title === state.current);
  const part = cur >= 0 ? partOf[cur]! : (state.part ?? 0);
  return chapters
    .map((c, index) => ({ ...c, index, parent: parent[index]!, on: path.has(index) }))
    .filter((l) => partOf[l.index] === part && (!l.hidden || path.has(l.index)))
    .filter((l) => toc || l.level === 0 || path.has(l.parent) || path.has(l.index));
}

const BULLET = "•";

/**
 * The agenda list: as wide as the box (or `listWidth`, centred in it), each row as tall as its wrapped
 * label plus padding. A list too tall for the box takes a smaller font; rows that do not fit even at the smallest
 * are dropped, with a reason.
 */
export function agendaLayout(state: AgendaState) {
  const lines = agendaLines(state);
  const bullets = state.bullets !== false;
  const at = (fs: number) => {
    const pad = em(fs, SPACE.gap);
    // The bullet hangs in one step; each level indents by another.
    const hang = lineWidth(BULLET, { size: fs }) + pad;
    const indentOf = (l: Line) => pad + l.level * hang + (bullets ? hang : 0);
    const natural = Math.max(0, ...lines.map((l) => indentOf(l) + lineWidth(l.title, { size: fs, bold: l.on }) + pad));
    const wanted = state.listWidth === "fit" ? natural : (state.listWidth ?? state.widthPt);
    const width = Math.min(state.widthPt, wanted);
    const gap = em(fs, SPACE.pad);
    let fits = true;
    const heights = lines.map((l) => {
      const m = measure(l.title, { size: fs, bold: l.on }, width - indentOf(l) - pad);
      if (m.width > width - indentOf(l) - pad + SLACK) fits = false;
      return m.height + 2 * pad;
    });
    const height = heights.reduce((s, h) => s + h + gap, -gap);
    return { fs, pad, gap, hang, indentOf, width, heights, height, fits: fits && height <= state.heightPt };
  };
  const fit = at(largestSize(state.fontSize ?? OFFICE.bodySize, (s) => at(s).fits) ?? MIN_FONT);
  const top = Math.max(0, (state.heightPt - fit.height) / 2);
  const tops = offsets(fit.heights, top, fit.gap);
  return {
    ...fit,
    left: (state.widthPt - fit.width) / 2,
    rows: lines.map((line, i) => ({ line, top: tops[i]!, height: fit.heights[i]! })),
  };
}

export function agendaScene(state: AgendaState): Scene {
  const { fs, pad, gap, hang, width, left, rows, indentOf } = agendaLayout(state);
  const style = state.style ?? "boxed";
  const marks: Mark[] = [frameMark(state.widthPt, state.heightPt)];
  const dropped: Dropped[] = [];
  rows.forEach(({ line: l, top, height }, i) => {
    const key = `chapter:${l.index}`;
    const box = rectAt(left, top, width, height);
    if (top + height > state.heightPt) {
      dropped.push({ text: l.title, box, reason: "no room for the chapter in the frame" });
      return;
    }
    const filled = style === "boxed" || (style === "flat" && l.on);
    if (filled) marks.push({ kind: "rect", role: "row", key, rect: box, fill: l.on ? state.highlightColor : state.fillColor });
    else if (style === "flat" && i > 0 && !rows[i - 1]!.line.on) {
      const y = top - gap / 2;
      marks.push(line({ x: left, y }, { x: left + width, y }, "rule", { color: state.fillColor, weight: STROKE.axis }));
    }
    const color = l.on ? (filled ? COLORS.onDark : state.highlightColor) : COLORS.ink;
    const textStyle = { size: fs, bold: l.on, color, align: "left" as const };
    const x = left + indentOf(l);
    const body = rectAt(x, top + pad, Math.max(0, left + width - pad - x), height - 2 * pad);
    const r = boxText(l.title, textStyle, body, 0, 0, "chapter", key);
    if ("dropped" in r) return void dropped.push(r.dropped);
    marks.push(r.mark);
    if (state.bullets !== false) {
      const b = boxText(BULLET, { ...textStyle, size: r.mark.style.size }, rectAt(x - hang, top + pad, hang, height - 2 * pad), 0, 0, "bullet", key);
      if ("mark" in b) marks.push(b.mark);
    }
  });
  return { width: state.widthPt, height: state.heightPt, marks, dropped };
}

export function renderAgenda(slide: Slide, state: AgendaState): void {
  emit(agendaScene(state), slide);
}

export const agendaComponent: PptxComponent<AgendaState> = {
  type: "reducto.agenda",
  fallback: (state) => chartFallback(state, (slide) => renderAgenda(slide, state)),
};
