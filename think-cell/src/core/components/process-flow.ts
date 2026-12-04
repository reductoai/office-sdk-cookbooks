import type { PptxComponent } from "@reductoai/pptx/components";
import type { Slide } from "./native-chart.ts";
import {
  chartFallback,
  type Datasheet,
  THEME_FONT,
  addLabel,
  fontSizeOf,
  textWidth,
  wordFit,
  wrapLines,
} from "./shared.ts";

/** A pentagon or chevron heading one column of the flow. */
export type ProcessStep = { label: string; color?: string };

/** A row of text boxes under the steps; `title` fills the row title column. */
export type ProcessRow = { title: string; cells: string[] };

/** A bar above the steps that spans a run of them, such as a phase or a workstream. */
export type ProcessGroup = { label: string; from: string; to: string; color?: string };

export type CellFill = "none" | "accent" | "tint" | "grey";

/** One text box over a run of steps in a row, with its own fill; it shows the `from` cell's text. */
export type ProcessCell = {
  row: string;
  from: string;
  to: string;
  fill?: CellFill;
  bold?: boolean;
};

export type ProcessFlowState = {
  widthPt: number;
  heightPt: number;
  steps: ProcessStep[];
  rows: ProcessRow[];
  groups: ProcessGroup[];
  /** The step in focus: drawn solid, the others tinted. null tints every step. */
  current: string | null;
  numbered: boolean;
  showRowTitles: boolean;
  striping: "none" | "rows" | "columns";
  stepColor: string;
  groupColor: string;
  /** Text boxes that span steps or have their own fill; the other cells are plain, one per step. */
  cells?: ProcessCell[];
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  datasheet?: Datasheet;
};

export const DEFAULT_PROCESS_FLOW: ProcessFlowState = {
  widthPt: 864,
  heightPt: 392,
  numbered: true,
  showRowTitles: true,
  striping: "none",
  current: null,
  stepColor: "#A61C1C",
  groupColor: "#7F1D1D",
  steps: [
    { label: "Diagnose" },
    { label: "Design" },
    { label: "Pilot" },
    { label: "Roll out" },
    { label: "Sustain" },
  ],
  groups: [
    { label: "Operating model transformation", from: "Diagnose", to: "Sustain" },
    { label: "Phase 1: Strategy", from: "Diagnose", to: "Design" },
    { label: "Phase 2: Implementation", from: "Pilot", to: "Sustain" },
  ],
  rows: [
    {
      title: "Objectives",
      cells: [
        "Build a fact base on cost, service levels and pain points across all regions",
        "Define the target operating model and a business case the board can sign off",
        "Prove the new model works in two regions before committing to scale",
        "Move every region onto the new model in three waves with no service dip",
        "Lock in the savings and hand ownership to line management",
      ],
    },
    {
      title: "Key activities",
      cells: [
        "60+ interviews, data room build, cost and KPI benchmarks against 8 peers",
        "Design workshops with process owners; org, process and IT blueprints",
        "Agile sprints with weekly steering; daily issue log and quick fixes",
        "Wave plans, change agent network, training and cut-over playbooks",
        "Performance dialogues, quarterly reviews, continuous improvement cells",
      ],
    },
    {
      title: "Deliverables",
      cells: [
        "Baseline report and opportunity map",
        "Target operating model and signed business case",
        "Pilot results and go / no-go decision",
        "All regions live on the new model",
        "KPI dashboard and handover pack",
      ],
    },
    {
      title: "Owners",
      cells: [
        "Core team",
        "Core team, process owners",
        "Pilot region leads",
        "Regional MDs",
        "Line management",
      ],
    },
    {
      title: "Timing",
      cells: ["Weeks 1–6", "Weeks 7–12", "Months 4–6", "Months 7–15", "Month 16 onwards"],
    },
  ],
};

const GAP = 5;
const LANE_GAP = 4;
const BADGE = 15;
// think-cell's chevron point: adj 18282 of the shape height.
const DEPTH = 0.18282;
const INK = "#000000";
const laneH = (state: ProcessFlowState) => Math.round(fontSizeOf(state) * 1.2 + 6);

/** Mixes `hex` with white; `t` is the share of `hex`. */
export function tint(hex: string, t: number): string {
  const n = Number.parseInt(hex.replace("#", ""), 16);
  const ch = (shift: number) => Math.round(255 - (255 - ((n >> shift) & 255)) * t);
  return (
    "#" +
    [16, 8, 0]
      .map((sh) => ch(sh).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase()
  );
}

/** Each group's lane: wider groups sit higher, and a group takes the first lane where it overlaps none. */
export function groupLanes(
  state: ProcessFlowState,
): { group: ProcessGroup; a: number; b: number; lane: number }[] {
  const index = new Map(state.steps.map((s, i) => [s.label, i]));
  const spans = state.groups.flatMap((group) => {
    const i = index.get(group.from);
    const j = index.get(group.to);
    return i === undefined || j === undefined
      ? []
      : [{ group, a: Math.min(i, j), b: Math.max(i, j), lane: 0 }];
  });
  spans.sort((x, y) => y.b - y.a - (x.b - x.a));
  const lanes: [number, number][][] = [];
  for (const span of spans) {
    let lane = lanes.findIndex((taken) => taken.every(([x, y]) => span.b < x || span.a > y));
    if (lane < 0) lane = lanes.push([]) - 1;
    lanes[lane]!.push([span.a, span.b]);
    span.lane = lane;
  }
  return spans;
}

/** A free label for a copy of `label`: "Pilot 2", "Pilot 3", and so on. */
function copyLabel(taken: string[], label: string): string {
  const base = label.replace(/ \d+$/, "");
  let n = 2;
  while (taken.includes(`${base} ${n}`)) n++;
  return `${base} ${n}`;
}

/** think-cell's Duplicate to the right: a copy of the step and its text in every row, just after it. */
export function duplicateStep(state: ProcessFlowState, label: string): ProcessFlowState {
  const i = state.steps.findIndex((s) => s.label === label);
  if (i < 0) return state;
  const copy = {
    ...state.steps[i]!,
    label: copyLabel(
      state.steps.map((s) => s.label),
      label,
    ),
  };
  return {
    ...state,
    steps: state.steps.toSpliced(i + 1, 0, copy),
    rows: state.rows.map((r) => ({ ...r, cells: r.cells.toSpliced(i + 1, 0, r.cells[i] ?? "") })),
  };
}

/** think-cell's Duplicate below: a copy of the row and its text, just under it. */
export function duplicateRow(state: ProcessFlowState, index: number): ProcessFlowState {
  const row = state.rows[index];
  if (!row) return state;
  const title = copyLabel(
    state.rows.map((r) => r.title),
    row.title,
  );
  const copies = (state.cells ?? [])
    .filter((c) => c.row === row.title)
    .map((c) => ({ ...c, row: title }));
  return {
    ...state,
    rows: state.rows.toSpliced(index + 1, 0, { title, cells: [...row.cells] }),
    cells: state.cells && [...state.cells, ...copies],
  };
}

/** One drawn text box: steps `a` to `b` of a row, with the format that made it, if any. */
type CellBox = { a: number; b: number; text: string; format?: ProcessCell };

/** A row's text boxes left to right; a format's span wins over the plain cells under it. */
export function rowBoxes(state: ProcessFlowState, ri: number): CellBox[] {
  const row = state.rows[ri]!;
  const index = new Map(state.steps.map((s, i) => [s.label, i]));
  const owner = Array<CellBox | undefined>(state.steps.length);
  for (const format of state.cells ?? []) {
    const i = index.get(format.from);
    const j = index.get(format.to);
    if (format.row !== row.title || i === undefined || j === undefined) continue;
    const [a, b] = [Math.min(i, j), Math.max(i, j)];
    if (owner.slice(a, b + 1).some(Boolean)) continue;
    const box = { a, b, text: row.cells[a] ?? "", format };
    owner.fill(box, a, b + 1);
  }
  return state.steps.flatMap((_, i) => {
    const box = owner[i];
    if (!box) return [{ a: i, b: i, text: row.cells[i] ?? "" }];
    return box.a === i ? [box] : [];
  });
}

type Frame = {
  left: number;
  stepW: number;
  pitch: number;
  depth: number;
  top: number;
  stepH: number;
  stepSize: number;
  cellSize: number;
  titleSize: number;
  rows: { top: number; h: number }[];
  bottom: number;
};

/** Lines `text` takes when wrapped; none when it is blank. */
const wrapped = (text: string, size: number, width: number) =>
  text.trim() ? wrapLines(text, size, width) : 0;

const longestWord = (texts: string[]) =>
  texts.flatMap((t) => t.split(/\s+/)).reduce((m, w) => Math.max(m, textWidth(w, 1)), 0);

/** The largest size from `max` down to `min` whose longest word fits `width`. */
function sizeForWords(texts: string[], width: number, max: number, min: number): number {
  const em = longestWord(texts);
  return em ? Math.max(min, Math.min(max, Math.floor((width / em) * 2) / 2)) : max;
}

function stepGeometry(state: ProcessFlowState, left: number) {
  const n = Math.max(1, state.steps.length);
  const avail = state.widthPt - left;
  const labels = state.steps.map((s) => s.label);
  const shape = (stepH: number) => {
    const depth = DEPTH * stepH;
    const stepW = (avail + (n - 1) * (depth - GAP)) / n;
    return { depth, stepW, labelW: stepW - 2 * depth - 2 };
  };
  const fit = (labelW: number) => {
    const stepSize = sizeForWords(labels, labelW, fontSizeOf(state), 7);
    const lines = Math.max(1, ...labels.map((l) => wrapped(l, stepSize, labelW)));
    return { stepSize, stepH: Math.max(32, lines * stepSize * 1.2 + 12) };
  };
  let f = fit(shape(32).labelW);
  for (let i = 0; i < 3; i++) {
    const next = fit(shape(f.stepH).labelW);
    if (next.stepH <= f.stepH && next.stepSize >= f.stepSize) break;
    f = next;
  }
  const g = shape(f.stepH);
  return { ...f, depth: g.depth, stepW: g.stepW, pitch: g.stepW - g.depth + GAP };
}

function titleWidth(state: ProcessFlowState): number {
  if (!state.showRowTitles || state.rows.length === 0) return 0;
  const widest = Math.max(...state.rows.map((r) => textWidth(r.title, 9) + 18));
  return Math.min(state.widthPt * 0.14, Math.max(48, widest)) + 4;
}

type RowFonts = {
  cellW: number;
  pitch: number;
  cellSize: number;
  titleW: number;
  titleSize: number;
};

function layoutRows(state: ProcessFlowState, fonts: RowFonts, y: number) {
  const { cellW, pitch, cellSize, titleW, titleSize } = fonts;
  const rows = state.rows.map((row, ri) => {
    const lines = Math.max(
      1,
      ...rowBoxes(state, ri).map((c) => wrapped(c.text, cellSize, cellW + (c.b - c.a) * pitch)),
    );
    const titleLines = titleW > 0 ? wrapped(row.title, titleSize, titleW) : 0;
    const titleH = titleLines * titleSize * 1.2 + 6;
    const h = Math.max(lines * cellSize * 1.2 + 8, titleH);
    const r = { top: y, h, titleH };
    y += h;
    return r;
  });
  const last = rows.at(-1);
  if (last) last.h = Math.max(last.h - 3, last.titleH);
  return rows.map(({ top, h }) => ({ top, h }));
}

/** Shares `spare` height evenly across the rows; text stays at the top of each row. */
function fillRows(rows: { top: number; h: number }[], spare: number) {
  if (spare <= 0 || rows.length === 0) return rows;
  const add = spare / rows.length;
  return rows.map((r, k) => ({ top: r.top + k * add, h: r.h + add }));
}

/**
 * Lays out the flow `widthPt` wide and at least `heightPt` tall: text wraps and rows grow to fit it,
 * extra height goes to the rows, and fonts shrink only when a word is wider than its column.
 */
export function processFlowFrame(state: ProcessFlowState): Frame {
  const left = titleWidth(state);
  const g = stepGeometry(state, left);
  const laneCount = groupLanes(state).reduce((m, l) => Math.max(m, l.lane + 1), 0);
  const top = laneCount * (laneH(state) + LANE_GAP) + (state.numbered ? 4.5 : 0);
  const rowsTop = top + g.stepH + 4;
  const cellW = g.pitch - GAP - 4;
  const titleW = left > 0 ? left - 12 : 0;
  const fonts: RowFonts = {
    cellW,
    pitch: g.pitch,
    cellSize: sizeForWords(
      state.rows.flatMap((r) => r.cells),
      cellW,
      fontSizeOf(state),
      7,
    ),
    titleW,
    // Row titles are bold, which runs about a tenth wider than the regular advances.
    titleSize: sizeForWords(
      state.rows.map((r) => r.title),
      titleW / 1.1,
      fontSizeOf(state),
      7,
    ),
  };
  let rows = layoutRows(state, fonts, rowsTop);
  const bottomOf = () => rows.reduce((y, r) => Math.max(y, r.top + r.h), rowsTop);
  rows = fillRows(rows, state.heightPt - bottomOf());
  const { cellSize, titleSize } = fonts;
  return { left, top, rows, bottom: bottomOf(), cellSize, titleSize, ...g };
}

const stepX = (f: Frame, i: number) => f.left + i * f.pitch;

type Box = { left: number; top: number; width: number; height: number };
type GeoShape = ReturnType<Slide["shapes"]["addGeometricShape"]>;
type TextOpts = {
  size: number;
  color: string;
  bold?: boolean;
  inset?: [number, number];
  /** A RoundRectangle's corner radius as a fraction of its short side; the corners inset its text. */
  round?: number;
};

/** A filled shape that holds its own text, as think-cell's chevrons do; autofit stays off so it keeps its size. */
function textShape(
  slide: Slide,
  kind: Parameters<Slide["shapes"]["addGeometricShape"]>[0],
  box: Box,
  fill: string,
  text: string,
  opts: TextOpts,
): GeoShape {
  const shape = slide.shapes.addGeometricShape(kind, box);
  shape.fill.setSolidColor(fill);
  shape.lineFormat.visible = false;
  const tf = shape.textFrame;
  tf.autoSizeSetting = "AutoSizeNone";
  tf.wordWrap = true;
  const [l, r] = opts.inset ?? [2, 2];
  [tf.leftMargin, tf.rightMargin] = [l, r];
  let corner = 0;
  if (opts.round !== undefined) {
    shape.adjustments.set(0, opts.round);
    corner = 2 * 0.29289 * opts.round * Math.min(box.width, box.height);
  }
  tf.topMargin = 0;
  tf.bottomMargin = 0;
  tf.verticalAlignment = "Middle";
  tf.textRange.text = text;
  tf.textRange.paragraphFormat.horizontalAlignment = "Center";
  Object.assign(tf.textRange.font, {
    name: THEME_FONT,
    // A word too long for the shape shrinks the text rather than break.
    size: wordFit(text, box.width - l - r - corner - 1, opts.size, opts.bold),
    color: opts.color,
    bold: opts.bold ?? false,
  });
  return shape;
}

function drawGroups(slide: Slide, state: ProcessFlowState, f: Frame): void {
  const lanes = groupLanes(state);
  for (const { group, a, b, lane } of lanes) {
    // A group that runs into the next one in its lane stops short of it.
    const next = lanes.some((o) => o.lane === lane && o.a === b + 1);
    const right = next
      ? Math.min(stepX(f, b) + f.stepW, stepX(f, b + 1) - 4)
      : stepX(f, b) + f.stepW;
    const box = {
      left: stepX(f, a),
      top: lane * (laneH(state) + LANE_GAP),
      width: right - stepX(f, a),
      height: laneH(state),
    };
    const opts = {
      size: fontSizeOf(state) - 2,
      color: "#FFFFFF",
      bold: true,
      inset: [6, 6] as [number, number],
      round: 0.2,
    };
    textShape(slide, "RoundRectangle", box, group.color ?? state.groupColor, group.label, opts);
  }
}

function drawSteps(slide: Slide, state: ProcessFlowState, f: Frame): void {
  state.steps.forEach((step, i) => {
    const focus = step.label === state.current;
    const color = step.color ?? state.stepColor;
    const box = { left: stepX(f, i), top: f.top, width: f.stepW, height: f.stepH };
    const shape = textShape(
      slide,
      i === 0 ? "HomePlate" : "Chevron",
      box,
      focus ? color : "#FFFFFF",
      step.label,
      {
        size: f.stepSize,
        color: focus ? "#FFFFFF" : INK,
        bold: focus,
        inset: [i === 0 ? 4 : 1, 1],
      },
    );
    // think-cell draws chevrons white with a 0.75pt text-colour outline.
    if (!focus) {
      shape.lineFormat.visible = true;
      shape.lineFormat.color = INK;
      shape.lineFormat.weight = 0.75;
    }
    shape.adjustments.set(0, f.depth / Math.min(f.stepW, f.stepH));
    if (state.numbered) drawBadge(slide, String(i + 1), Math.max(0, box.left - 1.5), f.top - 4.5);
  });
}

function drawBadge(slide: Slide, text: string, left: number, top: number) {
  const box = { left, top, width: BADGE, height: BADGE };
  const dot = textShape(slide, "Ellipse", box, "#FFFFFF", text, {
    size: 8,
    color: INK,
    bold: true,
    inset: [0, 0],
  });
  dot.lineFormat.visible = true;
  dot.lineFormat.color = INK;
  dot.lineFormat.weight = 0.75;
}

function stripe(state: ProcessFlowState, ri: number, ci: number): boolean {
  if (state.striping === "rows") return ri % 2 === 0;
  if (state.striping === "columns") return ci % 2 === 0;
  return false;
}

function drawRowTitle(
  slide: Slide,
  state: ProcessFlowState,
  f: Frame,
  title: string,
  top: number,
  h: number,
) {
  const box = { left: 0, top: top + 1, width: f.left - 4, height: h - 2 };
  const opts = {
    size: f.titleSize,
    color: "#FFFFFF",
    bold: true,
    inset: [4, 4] as [number, number],
    round: 0.12,
  };
  textShape(slide, "RoundRectangle", box, state.groupColor, title, opts);
}

function cellFill(state: ProcessFlowState, box: CellBox, ri: number): string | null {
  const fill = box.format?.fill ?? "none";
  if (fill === "accent") return state.stepColor;
  if (fill === "tint") return tint(state.stepColor, 0.18);
  if (fill === "grey") return "#E5E7EB";
  return stripe(state, ri, box.a) ? tint(state.stepColor, 0.07) : null;
}

function drawCell(slide: Slide, state: ProcessFlowState, f: Frame, ri: number, box: CellBox) {
  const { top, h } = f.rows[ri]!;
  const left = stepX(f, box.a);
  const width = stepX(f, box.b) + f.pitch - GAP - left;
  const fill = cellFill(state, box, ri);
  if (fill) {
    const bg = slide.shapes.addGeometricShape("Rectangle", { left, top, width, height: h });
    bg.fill.setSolidColor(fill);
    bg.lineFormat.visible = false;
  }
  if (!box.text) return;
  const accent = box.format?.fill === "accent";
  addLabel(
    slide,
    box.text,
    { left: left + 2, top: top + 4, width: width - 4, height: h - 6 },
    {
      size: f.cellSize,
      color: accent ? "#FFFFFF" : INK,
      bold: box.format?.bold ?? false,
      align: "Left",
      valign: "Top",
    },
  ).textFrame.autoSizeSetting = "AutoSizeNone";
}

function drawRows(slide: Slide, state: ProcessFlowState, f: Frame): void {
  state.rows.forEach((row, ri) => {
    const { top, h } = f.rows[ri]!;
    if (ri > 0) {
      const rule = slide.shapes.addLine("Straight", {
        left: f.left,
        top,
        width: state.widthPt - f.left,
        height: 0,
      });
      rule.lineFormat.color = "#CBD5E1";
      rule.lineFormat.weight = 0.5;
    }
    if (state.showRowTitles && f.left > 0) drawRowTitle(slide, state, f, row.title, top, h);
    for (const box of rowBoxes(state, ri)) drawCell(slide, state, f, ri, box);
  });
}

/** Renders a think-cell process flow: group bars, a pentagon then chevrons, and rows of text boxes beneath. */
export function renderProcessFlow(slide: Slide, state: ProcessFlowState): Frame {
  const f = processFlowFrame(state);
  drawGroups(slide, state, f);
  drawRows(slide, state, f);
  drawSteps(slide, state, f);
  return f;
}

/** `state` with its height set to fit its content. */
export function fitProcessFlow(state: ProcessFlowState): ProcessFlowState {
  return { ...state, heightPt: processFlowFrame({ ...state, heightPt: 0 }).bottom };
}

export const processFlowComponent: PptxComponent<ProcessFlowState> = {
  type: "reducto.processFlow",
  fallback: (state) =>
    chartFallback(state, (slide) => {
      const box = slide.shapes.addGeometricShape("Rectangle", {
        left: 0,
        top: 0,
        width: state.widthPt,
        height: processFlowFrame(state).bottom,
      });
      box.fill.clear();
      box.lineFormat.visible = false;
      renderProcessFlow(slide, state);
    }),
};
