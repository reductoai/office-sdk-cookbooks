import type { PptxComponent } from "@reductoai/pptx/components";
import type { Slide } from "./native-chart.ts";
import { chartFallback, type Datasheet, addLabel, fontSizeOf } from "./shared.ts";

/** A chapter line; level 0 is a chapter, 1 a subchapter, 2 a sub-subchapter. */
export type AgendaChapter = {
  title: string;
  level: number;
  /** Split Agenda: this chapter opens a separate agenda, as for an appendix. */
  split?: boolean;
  /** Crossed eye: left out of every agenda but its own slide's. */
  hidden?: boolean;
};

export type AgendaStyle = "boxed" | "flat" | "plain";

export type AgendaState = {
  widthPt: number;
  heightPt: number;
  chapters: AgendaChapter[];
  /** The chapter this agenda slide opens; null shows a plain table of contents. */
  current: string | null;
  /** On a table of contents (no current chapter), which split part it lists; 0 by default. */
  part?: number;
  /** Agenda copies with the same id share one chapter list. */
  agendaId: string;
  highlightColor: string;
  fillColor: string;
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  /** think-cell's agenda style: filled bars, a bar on the current chapter only, or text only. */
  style?: AgendaStyle;
  datasheet?: Datasheet;
};

export const DEFAULT_AGENDA: AgendaState = {
  widthPt: 864,
  heightPt: 392,
  agendaId: "agenda",
  current: null,
  highlightColor: "#A61C1C",
  // Office theme bg2, think-cell's agenda fill.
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
const ROW_GAP = 3;
const INSET = 11.25;
const INDENT = 18;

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
 * subchapters show only under a highlighted chapter, as think-cell collapses the others.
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

export function renderAgenda(slide: Slide, state: AgendaState): void {
  const lines = agendaLines(state);
  // think-cell pads each line 11.25pt around its text and parts lines with a 3pt white outline.
  const want = fontSizeOf(state);
  const pitch = Math.min(
    want * 1.08 + 2 * INSET + ROW_GAP,
    state.heightPt / Math.max(1, lines.length),
  );
  const h = pitch - ROW_GAP;
  const fs = Math.max(8, Math.min(want, (h - 4) / 1.08));
  const style = state.style ?? "boxed";
  lines.forEach((line, i) => {
    const top = i * pitch;
    const filled = style === "boxed" || (style === "flat" && line.on);
    if (filled) {
      const bar = slide.shapes.addGeometricShape("Rectangle", {
        left: 0,
        top,
        width: state.widthPt,
        height: h,
      });
      bar.fill.setSolidColor(line.on ? state.highlightColor : state.fillColor);
      bar.lineFormat.visible = false;
    } else if (style === "flat" && i > 0 && !lines[i - 1]!.on) {
      const rule = slide.shapes.addLine("Straight", {
        left: 0,
        top: top - ROW_GAP / 2,
        width: state.widthPt,
        height: 0,
      });
      rule.lineFormat.color = state.fillColor;
      rule.lineFormat.weight = 0.75;
    }
    const color = line.on ? (filled ? "#FFFFFF" : state.highlightColor) : "#000000";
    const indent = INSET + line.level * INDENT;
    addLabel(
      slide,
      line.title,
      { left: indent, top, width: state.widthPt - indent - INSET, height: h },
      { size: fs, color, bold: line.on, align: "Left" },
    );
  });
}

export const agendaComponent: PptxComponent<AgendaState> = {
  type: "reducto.agenda",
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
      renderAgenda(slide, state);
    }),
};
