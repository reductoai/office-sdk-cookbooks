import type { PptxComponent } from "@reductoai/pptx/components";
import {
  COLORS,
  EPS,
  MAX_ROUNDS,
  MIN_FONT,
  OFFICE,
  OPACITY,
  SPACE,
  STROKE,
  type Dropped,
  type Mark,
  type Rect,
  type Scene,
  type TextStyle,
  type Track,
  QUARTER_TURN,
  boxTexts,
  legend,
  type BoxedText,
  em,
  fitsTracks,
  frameMark,
  largestSize,
  line,
  lineHeight,
  lineWidth,
  longestWord,
  measure,
  offsets,
  rectAt,
  tint,
  tracks,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import type { Slide } from "../chart/native.ts";
import * as z from "zod";
import { chartFallback, Datasheet, fontSizeOf } from "./shared.ts";
import { SpanGroup, chainDepth, chainHeight, chainInset, chainMarks, groupMarks, laneCount, lanesOf, rounded } from "./chain.ts";

/** A pentagon or chevron heading one column of the flow. */
export const ProcessStep = z.strictObject({ label: z.string(), color: z.string().optional() });
export type ProcessStep = z.infer<typeof ProcessStep>;

/** A row of text boxes under the steps; `title` fills the row title column. */
export const ProcessRow = z.strictObject({ title: z.string(), cells: z.array(z.string()) });
export type ProcessRow = z.infer<typeof ProcessRow>;

/** A bar above the steps that spans a run of them, such as a phase or a workstream. */
export const ProcessGroup = SpanGroup;
export type ProcessGroup = z.infer<typeof ProcessGroup>;

/** A label left of a run of rows, such as core processes or support activities; `from` and `to` are row titles. */
export const ProcessRowGroup = z.strictObject({ label: z.string(), from: z.string(), to: z.string() });
export type ProcessRowGroup = z.infer<typeof ProcessRowGroup>;

export const CellFill = z.enum(["none", "accent", "tint", "grey"]);
export type CellFill = z.infer<typeof CellFill>;

/** One text box over a run of steps in a row, with its own fill; it shows the `from` cell's text. */
export const ProcessCell = z.strictObject({
  row: z.string(),
  from: z.string(),
  to: z.string(),
  fill: CellFill.optional(),
  bold: z.boolean().optional(),
});
export type ProcessCell = z.infer<typeof ProcessCell>;

export const ProcessFlowState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  steps: z.array(ProcessStep),
  rows: z.array(ProcessRow),
  groups: z.array(ProcessGroup),
  /** The step in focus: drawn solid, the others tinted. null tints every step. */
  current: z.string().nullable(),
  numbered: z.boolean(),
  showRowTitles: z.boolean(),
  striping: z.enum(["none", "rows", "columns"]),
  stepColor: z.string(),
  groupColor: z.string(),
  /** Text boxes that span steps or have their own fill; the other cells are plain, one per step. */
  cells: z.array(ProcessCell).optional(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  /** Labels set on end left of runs of rows, with a bracket; `from` and `to` are row titles. */
  rowGroups: z.array(ProcessRowGroup).optional(),
  /** What accent-filled cells mean: a square in the accent and this text under the flow. */
  legend: z.string().optional(),
  datasheet: Datasheet.optional(),
});
export type ProcessFlowState = z.infer<typeof ProcessFlowState>;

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

const CHAIN_STEPS = ["Design", "Sourcing", "Production", "Distribution", "Retail", "After-sales"];
const SUPPORT = ["Brand and marketing", "IT and data platforms", "People and skills", "Finance and procurement"];

export const DEFAULT_VALUE_CHAIN: ProcessFlowState = {
  widthPt: 864,
  heightPt: 392,
  numbered: false,
  showRowTitles: false,
  striping: "none",
  current: null,
  stepColor: "#1F4E79",
  groupColor: "#1F4E79",
  steps: CHAIN_STEPS.map((label) => ({ label })),
  groups: [
    { label: "Develop", from: "Design", to: "Sourcing" },
    { label: "Make", from: "Production", to: "Distribution" },
    { label: "Sell", from: "Retail", to: "After-sales" },
  ],
  rows: [
    {
      title: "Plan",
      cells: ["Trend scouting and **seasonal ranges**", "Supplier scorecards", "Capacity planning", "Network design", "Store clustering", "Returns forecasting"],
    },
    {
      title: "Execute",
      cells: ["Sampling and fit tests", "Fabric buying", "Cut, sew and finish in **own plants**", "Regional hubs and cross-docks", "Stores, web shop and marketplaces", ""],
    },
    {
      title: "Control",
      cells: ["Range reviews", "Audits for labour and quality", "Yield and defect tracking", "On-time delivery", "Sell-through and markdowns", "Repair and resale programme"],
    },
    ...SUPPORT.map((title) => ({ title, cells: [title, "", "", "", "", ""] })),
  ],
  cells: [
    ...["Plan", "Execute", "Control"].flatMap((row) => CHAIN_STEPS.map((from) => ({ row, from, to: from, fill: "tint" as const }))).map((c) =>
      (c.row === "Execute" && c.from === "Production") || (c.row === "Plan" && c.from === "Retail") ? { ...c, fill: "accent" as const } : c,
    ),
    ...SUPPORT.map((row) => ({ row, from: "Design", to: "After-sales", fill: "grey" as const })),
  ],
  rowGroups: [
    { label: "Core processes", from: "Plan", to: "Control" },
    { label: "Support activities", from: SUPPORT[0]!, to: SUPPORT.at(-1)! },
  ],
  legend: "Where the plan concentrates investment",
};

export { tint };

/** Each group's lane: wider groups sit higher, and a group takes the first lane where it overlaps none. */
export function groupLanes(state: ProcessFlowState) {
  return lanesOf(
    state.steps.map((s) => s.label),
    state.groups,
  );
}

/** A free label for a copy of `label`: "Pilot 2", "Pilot 3", and so on. */
function copyLabel(taken: string[], label: string): string {
  const base = label.replace(/ \d+$/, "");
  let n = 2;
  while (taken.includes(`${base} ${n}`)) n++;
  return `${base} ${n}`;
}

/** Duplicate to the right: a copy of the step and its text in every row, just after it. */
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

/** Duplicate below: a copy of the row and its text, just under it. */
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

const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);

/** Each row group's run of rows, first to last, in the order given; a group naming a row that is not there is left out. */
export function rowGroupRuns(state: ProcessFlowState): { group: ProcessRowGroup; a: number; b: number }[] {
  const index = new Map(state.rows.map((r, i) => [r.title, i]));
  const runs: { group: ProcessRowGroup; a: number; b: number }[] = [];
  for (const group of state.rowGroups ?? []) {
    const i = index.get(group.from);
    const j = index.get(group.to);
    if (i === undefined || j === undefined) continue;
    const [a, b] = [Math.min(i, j), Math.max(i, j)];
    // A run that overlaps an earlier one is left out.
    if (!runs.some((r) => a <= r.b && b >= r.a)) runs.push({ group, a, b });
  }
  return runs;
}

/** The legend under the flow: a square in the accent and what accent cells mean. */
const accentLegend = (state: ProcessFlowState, fs: number) =>
  legend([{ text: state.legend ?? "", color: state.stepColor, swatch: "square" }], fs, state.widthPt, true);

const longestOf = (texts: string[], style: TextStyle) => Math.max(0, ...texts.map((t) => longestWord(t, style)));
const textHeight = (text: string, style: TextStyle, width: number) =>
  text.trim() ? measure(text, style, width).height : 0;

/** The flow's geometry at one font size, its rows fitted into `maxHeight` when they can be. */
function layoutAt(state: ProcessFlowState, fs: number, maxHeight: number) {
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const plain = { size: fs, inline: true };
  const bold = { size: fs, bold: true };
  const titled = state.showRowTitles && state.rows.length > 0;
  const titles = state.rows.map((r) => r.title);
  const stepH0 = lineHeight(fs) + 2 * pad;
  const badge = state.numbered ? lineHeight(fs) + pad : 0;
  const inset = (i: number, depth: number) => chainInset(i, depth, pad, badge);
  // The chevron's point and notch take a share of its height, so its height and width are solved together.
  let stepH = stepH0;
  let depth = 0;
  let cols: number[] = [];
  let titleW = 0;
  let fits = true;
  const runs = rowGroupRuns(state);
  // Row group labels stand on end, one line wide, with a bracket a pad from the rows.
  const groupW = runs.length ? lineHeight(fs) + pad : 0;
  const left = runs.length ? groupW + gap : 0;
  for (let round = 0; round < MAX_ROUNDS; round++) {
    depth = chainDepth(stepH);
    const colTracks: Track[] = state.steps.map((s, i) => {
      const min = Math.max(
        longestOf(state.rows.map((r) => r.cells[i] ?? ""), plain) + 2 * pad,
        longestWord(s.label, bold) + inset(i, depth),
      );
      return { min, want: min, grow: 1 };
    });
    const titleTrack: Track[] = titled
      ? [{ min: longestOf(titles, bold) + 2 * pad, want: Math.max(...titles.map((t) => lineWidth(t, bold))) + 2 * pad }]
      : [];
    const all = [...titleTrack, ...colTracks];
    const room = state.widthPt - left - (all.length - 1) * gap - depth;
    fits = fitsTracks(all, room);
    const sizes = tracks(all, Math.max(0, room));
    titleW = titled ? sizes[0]! : 0;
    cols = titled ? sizes.slice(1) : sizes;
    const h = chainHeight(state.steps.map((s) => s.label), { xs: [], cols, fs, pad }, depth, badge);
    if (h <= stepH + EPS) break;
    stepH = h;
  }
  const x0 = left + (titled ? titleW + gap : 0);
  const xs = offsets(cols, x0, gap);
  const spanW = (a: number, b: number) => xs[b]! + cols[b]! - xs[a]!;

  const lanes = groupLanes(state);
  const laneH = lineHeight(fs) + 2 * pad;
  const stepTop = laneCount(lanes) * (laneH + gap) + badge / 2;
  const rowsTop = stepTop + stepH + gap;

  const rowTracks: Track[] = state.rows.map((row, ri) => {
    const cells = rowBoxes(state, ri).map((c) => textHeight(c.text, plain, spanW(c.a, c.b) - 2 * pad));
    const title = titled ? textHeight(row.title, bold, titleW - 2 * pad) : 0;
    const h = Math.max(lineHeight(fs), title, ...cells) + 2 * pad;
    return { min: h, want: h, grow: 1 };
  });
  // A gap more between rows of different row groups.
  const groupOf = state.rows.map((_, ri) => runs.findIndex((r) => ri >= r.a && ri <= r.b));
  const air = groupOf.map((g, ri) => (ri > 0 && g !== groupOf[ri - 1] ? gap : 0));
  const key = state.legend?.trim() ? accentLegend(state, fs) : null;
  const legendH = key ? key.height + gap : 0;
  const roomH = maxHeight - rowsTop - legendH - sum(air);
  if (!fitsTracks(rowTracks, roomH)) fits = false;
  const rowHs = Number.isFinite(roomH) && fitsTracks(rowTracks, roomH) ? tracks(rowTracks, roomH) : rowTracks.map((t) => t.want);
  let y = rowsTop;
  const rowYs = rowHs.map((h, ri) => {
    y += air[ri]! + h;
    return y - h;
  });
  // A row group's label stands on end in one line, a pad shorter than its rows.
  const runFits = (r: (typeof runs)[number]) =>
    lineWidth(r.group.label, { size: fs, bold: true }) <= rowYs[r.b]! + rowHs[r.b]! - rowYs[r.a]! - pad + EPS;
  if (!runs.every(runFits)) fits = false;
  const bottom = (rowYs.length ? rowYs.at(-1)! + rowHs.at(-1)! : stepTop + stepH) + legendH;
  return { fs, pad, gap, inset, left, groupW, runs, titleW, cols, xs, spanW, depth, stepTop, stepH, laneH, badge, lanes, rowYs, rowHs, air, key, legendH, runFits, bottom, fits };
}

/**
 * Lays out the flow `widthPt` wide in `maxHeight` (its own height by default): columns are as wide as their longest
 * word and share the rest, rows are as tall as their wrapped text and share the spare height. The whole flow takes
 * the largest font at which it fits.
 */
export function processFlowFrame(state: ProcessFlowState, maxHeight = state.heightPt) {
  const fs = fontSizeOf(state);
  const size = largestSize(fs, (s) => layoutAt(state, s, maxHeight).fits) ?? MIN_FONT;
  return layoutAt(state, size, maxHeight);
}

function cellFill(state: ProcessFlowState, box: CellBox, ri: number): string | null {
  const fill = box.format?.fill ?? "none";
  if (fill === "accent") return state.stepColor;
  if (fill === "tint") return tint(state.stepColor, OPACITY.tint);
  if (fill === "grey") return COLORS.hairline;
  const striped = state.striping === "rows" ? ri % 2 === 0 : state.striping === "columns" && box.a % 2 === 0;
  return striped ? tint(state.stepColor, OPACITY.stripe) : null;
}

const TOGETHER = new Set(["group", "step", "cell", "row-group"]);

export function processFlowScene(state: ProcessFlowState): Scene {
  const f = processFlowFrame(state);
  const { fs, pad } = f;
  const W = state.widthPt;
  const H = state.heightPt;
  const marks: Mark[] = [frameMark(W, H)];
  const dropped: Dropped[] = [];
  // Texts of one role share a size, so they are set together once every box is known.
  const boxed: BoxedText[] = [];
  const text = (t: string, style: TextStyle & { color: string }, box: Rect, ax: number, ay: number, role: string, key: string) => {
    if (t.trim()) boxed.push({ text: t, style, box, ax, ay, role, key });
  };
  const ink = (box: Rect) => rectAt(box.left + pad, box.top + pad, box.width - 2 * pad, box.height - 2 * pad);

  const groups = groupMarks(f.lanes, f, 0, f.laneH, f.gap, state.groupColor);
  marks.push(...groups.marks);
  boxed.push(...groups.texts);

  state.rows.forEach((row, ri) => {
    const top = f.rowYs[ri]!;
    const h = f.rowHs[ri]!;
    if (top + h > H - f.legendH + EPS) {
      dropped.push({ text: row.title, box: rectAt(0, top, W, h), reason: "no room for the row in the frame" });
      return;
    }
    const x0 = f.left + (f.titleW > 0 ? f.titleW + f.gap : 0);
    // Rows of different row groups stand apart, and rows of boxes need no rule between them.
    const boxedRow = (i: number) => rowBoxes(state, i).some((c) => (c.format?.fill ?? "none") !== "none");
    if (ri > 0 && !f.air[ri] && !(boxedRow(ri) && boxedRow(ri - 1))) marks.push(line({ x: x0, y: top }, { x: W, y: top }, "rule", { color: COLORS.hairline, weight: STROKE.leader }));
    if (f.titleW > 0) {
      const key = `title:${ri}`;
      const rect = rectAt(f.left, top + pad / 2, f.titleW, h - pad);
      marks.push({ kind: "rect", role: "row-title", key, rect, fill: state.groupColor, ...rounded(rect, pad) });
      text(row.title, { size: fs, bold: true, color: COLORS.onDark }, ink(rect), 0.5, 0.5, "row-title", key);
    }
    for (const box of rowBoxes(state, ri)) {
      const key = `cell:${ri}:${box.a}`;
      // A filled cell is a box of its own, half a pad clear of the rows above and below; a stripe runs on.
      const boxed = (box.format?.fill ?? "none") !== "none";
      const rect = boxed ? rectAt(f.xs[box.a]!, top + pad / 2, f.spanW(box.a, box.b), h - pad) : rectAt(f.xs[box.a]!, top, f.spanW(box.a, box.b), h);
      const fill = box.text.trim() ? cellFill(state, box, ri) : null;
      if (fill) marks.push({ kind: "rect", role: "cell", key, rect, fill });
      const color = box.format?.fill === "accent" ? COLORS.onDark : COLORS.ink;
      text(box.text, { size: fs, bold: box.format?.bold ?? false, inline: true, color, align: "left" }, ink(rect), 0, 0, "cell", key);
    }
  });

  // Row groups: a label on end, reading upwards, centred on its run, and a bracket between it and the rows.
  const rotated = new Set<string>();
  for (const run of f.runs) {
    const { group, a, b } = run;
    const key = `row-group:${a}`;
    const top = f.rowYs[a]!;
    const end = f.rowYs[b]! + f.rowHs[b]!;
    if (end > H - f.legendH + EPS) continue;
    const bx = f.groupW - pad / 2;
    const tickW = pad / 2;
    marks.push({ kind: "path", role: "bracket", key, points: [{ x: bx + tickW, y: top }, { x: bx, y: top }, { x: bx, y: end }, { x: bx + tickW, y: end }], stroke: { color: COLORS.ink, weight: STROKE.leader } });
    const line1 = lineHeight(fs);
    const mid = (top + end) / 2;
    if (!f.runFits(run)) {
      dropped.push({ text: group.label, box: rectAt(0, top, f.groupW, end - top), reason: "the row group label is longer than its rows" });
      continue;
    }
    text(group.label, { size: fs, bold: true, color: COLORS.ink }, rectAt(line1 / 2 - (end - top - pad) / 2, mid - line1 / 2, Math.max(0, end - top - pad), line1), 0.5, 0.5, "row-group", key);
    rotated.add(key);
  }

  const steps = state.steps.map((step) => {
    const focus = step.label === state.current;
    return { label: step.label, fill: focus ? (step.color ?? state.stepColor) : COLORS.onDark, outline: !focus };
  });
  const chain = chainMarks(steps, f, f.stepTop, f.stepH, f.depth, f.badge);
  marks.push(...chain.marks);
  boxed.push(...chain.texts);
  // Step labels, group labels, cells and row group labels step down the shrink ladder together, the legend with them.
  const set = boxTexts(boxed.map((b) => (TOGETHER.has(b.role) ? { ...b, sizeGroup: "flow" } : b)));
  set.marks = set.marks.map((m) => (m.role === "row-group" && rotated.has(m.key ?? "") ? { ...m, rotation: -QUARTER_TURN } : m));
  const shared = set.marks.find((m) => TOGETHER.has(m.role ?? ""))?.style.size ?? fs;
  const key = f.key && accentLegend(state, Math.min(fs, shared));
  if (key) marks.push(...key.marks({ x: f.xs[0] ?? 0, y: H - key.height }));
  return { width: W, height: H, marks: [...marks, ...set.marks], dropped: [...dropped, ...set.dropped] };
}

/** Renders a process flow: group bars, a pentagon then chevrons, and rows of text boxes beneath. */
export function renderProcessFlow(slide: Slide, state: ProcessFlowState): void {
  emit(processFlowScene(state), slide);
}

/** `state` with its height set to fit its content at its font size. */
export function fitProcessFlow(state: ProcessFlowState): ProcessFlowState {
  return { ...state, heightPt: layoutAt(state, fontSizeOf(state), Infinity).bottom };
}

export const processFlowComponent: PptxComponent<ProcessFlowState> = {
  type: "reducto.processFlow",
  fallback: (state) => chartFallback(state, (slide) => renderProcessFlow(slide, state)),
};
