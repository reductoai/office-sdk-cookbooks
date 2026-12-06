// The Gantt chart: a calendar header over rows of timeline items, with label, Responsible and Status columns.
// ganttScene is pure; renderGantt emits it.
import type { PptxComponent } from "@reductoai/pptx/components";
import { emit } from "../chart/emit.ts";
import {
  type Candidate,
  type LabelSpec,
  type Mark,
  type Rect,
  type Scene,
  type Stroke,
  type TextStyle,
  COLORS,
  DAY_MS,
  EPS,
  QUARTER_TURN,
  LABEL_COST,
  SPACE,
  STROKE,
  beside,
  bottom,
  contains,
  em,
  tracks,
  fit,
  harveyBall,
  breakUnder,
  labelMarks,
  labelShapes,
  lineHeight,
  lineWidth,
  measure,
  parseDay,
  place,
  rectAt,
  scale,
  sizesFor,
  sliding,
  timeAxis,
  fmtDay,
} from "../chart/index.ts";
import type { Slide } from "../chart/native.ts";
import * as z from "zod";
import { type ChartCommon, chartFallback, type ConnectPoint, Datasheet, fontSizeOf } from "./shared.ts";
import { resolveAnchors } from "./gantt-anchors.ts";

export { anchorTarget, resolveAnchors } from "./gantt-anchors.ts";

/** Gantt items: bar, milestone, summary bar, process arrow and bracket; "none" leaves the row with just its label. */
export const GanttRowKind = z.enum(["bar", "milestone", "summary", "arrow", "bracket", "none"]);
export type GanttRowKind = z.infer<typeof GanttRowKind>;

/** One item on a row's timeline; a row holds one item and may hold more. */
export const GanttItem = z.strictObject({
  kind: GanttRowKind,
  /** ISO date `YYYY-MM-DD` (ignored for "none"). */
  start: z.string(),
  /** ISO date `YYYY-MM-DD` (defaults to `start` for milestones). */
  end: z.string().optional(),
  /** Optional bar label override (defaults to `task` or formatted date for milestones). */
  barLabel: z.string().optional(),
  /** Whether the item shows its date or date range: on by default for milestones and brackets. */
  dates: z.boolean().optional(),
  /** A bracket's look: a square bracket with a pointer (default), or a curly brace. */
  bracketStyle: z.enum(["square", "curly"]).optional(),
  /** A bar's look: solid fill (default) or a dashed outline with a white fill. */
  style: z.enum(["solid", "dashed"]).optional(),
  /** Optional color override for this item. */
  color: z.string().optional(),
  /** Edges pinned to another item's edge (`row:N:K|start`, or `Task|end` for a task name no other row has); they follow it. */
  anchor: z.strictObject({ start: z.string().optional(), end: z.string().optional() }).optional(),
});
export type GanttItem = z.infer<typeof GanttItem>;

export const GanttRow = GanttItem.extend({
  /** Workstream / phase group name. Adjacent rows with the same workstream share a header. */
  workstream: z.string(),
  task: z.string(),
  /** Further items drawn on the same row, after the row's own item. */
  items: z.array(GanttItem).optional(),
  /** A thin separator rule under this row (Add Separator). */
  separator: z.boolean().optional(),
  /** Optional completion fraction `0..1` (drawn as progress fill + Harvey ball). */
  progress: z.number().min(0).max(1).optional(),
  /** Optional owner / accountable team shown in the right-hand column. */
  owner: z.string().optional(),
});
export type GanttRow = z.infer<typeof GanttRow>;

/** A shaded date range; `bracket` adds a bracket with its dates under the chart, or on the first row with "top". */
export const GanttShade = z.strictObject({
  start: z.string(),
  end: z.string(),
  color: z.string().optional(),
  bracket: z.union([z.boolean(), z.literal("top")]).optional(),
});
export type GanttShade = z.infer<typeof GanttShade>;

export const GanttScaleUnit = z.enum(["year", "quarter", "month", "week"]);
export type GanttScaleUnit = z.infer<typeof GanttScaleUnit>;
/** First day of a calendar week: Sunday with US week numbers (a US locale) or Monday with ISO weeks. */
export const GanttWeekStart = z.enum(["sunday", "monday"]);
export type GanttWeekStart = z.infer<typeof GanttWeekStart>;

export const GanttState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  /** Optional explicit timeline bounds (`YYYY-MM-DD`); auto-derived from rows if omitted. */
  rangeStart: z.string().optional(),
  rangeEnd: z.string().optional(),
  /** Optional vertical "Today" reference date (`YYYY-MM-DD`). */
  today: z.string().optional(),
  /** Dashed date lines over the body; `label` (or true for the date) adds a pointer and caption. */
  dateLines: z
    .array(
      z.strictObject({
        date: z.string(),
        label: z.union([z.string(), z.literal(true)]).optional(),
        color: z.string().optional(),
      }),
    )
    .optional(),
  /** The calendar rows, top to bottom, in place of the automatic choice. */
  scale: z.array(GanttScaleUnit).optional(),
  weekStart: GanttWeekStart.optional(),
  todayLabel: z.string().optional(),
  /** Show the right-hand Owner column (default true if any row has an owner). */
  showOwner: z.boolean().optional(),
  /** One Responsible label over several rows, drawn with a vertical bracket; rows named by task. */
  ownerBrackets: z
    .array(z.strictObject({ from: z.string(), to: z.string(), label: z.string() }))
    .optional(),
  /** Show the right-hand Harvey Ball status column (default true if any row has progress). */
  showHarveyBalls: z.boolean().optional(),
  accentColor: z.string(),
  summaryColor: z.string(),
  milestoneColor: z.string(),
  rows: z.array(GanttRow),
  /** Shaded date ranges (holidays, freeze periods) behind every row; ISO dates, end inclusive. */
  shading: z.array(GanttShade).optional(),
  datasheet: Datasheet.optional(),
});
export type GanttState = z.infer<typeof GanttState>;

export const DEFAULT_GANTT: GanttState = {
  widthPt: 864,
  heightPt: 392,
  rangeStart: "2026-01-01",
  rangeEnd: "2026-09-30",
  today: "2026-04-15",
  todayLabel: "Today",
  showOwner: true,
  showHarveyBalls: true,
  // Bars, summaries and milestones take the text colour.
  accentColor: "#000000",
  summaryColor: "#000000",
  milestoneColor: "#000000",
  // August holiday freeze.
  shading: [{ start: "2026-08-03", end: "2026-08-21" }],
  rows: [
    {
      workstream: "1. Discovery & Diligence",
      task: "Commercial & tech diligence",
      kind: "bar",
      start: "2026-01-05",
      end: "2026-02-28",
      progress: 1,
      owner: "Strategy",
    },
    {
      workstream: "1. Discovery & Diligence",
      task: "Investment committee sign-off",
      kind: "milestone",
      start: "2026-03-05",
      progress: 1,
      owner: "IC / CFO",
    },
    {
      workstream: "2. Core Platform Build",
      task: "Data pipeline & API contract",
      kind: "bar",
      start: "2026-02-15",
      end: "2026-05-15",
      dates: true,
      progress: 0.75,
      owner: "Platform",
    },
    {
      workstream: "2. Core Platform Build",
      task: "Enterprise security & SOC2",
      kind: "arrow",
      start: "2026-04-01",
      end: "2026-06-30",
      progress: 0.5,
      owner: "SecOps",
    },
    {
      workstream: "2. Core Platform Build",
      task: "Pilot release (3 design partners)",
      kind: "milestone",
      start: "2026-06-20",
      progress: 0.25,
      owner: "Product",
    },
    {
      workstream: "3. Go-to-Market & Rollout",
      task: "Sales enablement & pricing",
      kind: "bar",
      start: "2026-06-01",
      end: "2026-08-15",
      progress: 0.25,
      owner: "RevOps",
    },
    {
      workstream: "3. Go-to-Market & Rollout",
      task: "General availability launch",
      kind: "milestone",
      start: "2026-09-10",
      progress: 0,
      owner: "GTM",
    },
  ],
};

/**
 * The date captions of a chart: day and abbreviated month name in its `locale` ("1 Mar", "Mar 1"), with the year
 * only when the timeline spans more than one.
 */
export function dateCaption(state: GanttState & ChartCommon): (ms: number) => string {
  const [lo, hi] = spanOf(state);
  const withYear = new Date(lo).getUTCFullYear() !== new Date(hi - DAY_MS).getUTCFullYear();
  return (ms) => fmtDay(ms, state.locale, withYear);
}

/** The process arrow fill. */
const PROCESS = "#467886";
const ITEM_KEY = (n: number, k: number) => `row:${n}:${k}`;

type Line = { kind: "group"; title: string } | { kind: "item"; row: GanttRow; n: number };

/** Rows as drawn: a bold title row whenever the workstream changes, then the task rows. */
function linesOf(rows: GanttRow[]): Line[] {
  let last = "";
  return rows.flatMap((row, n): Line[] => {
    const ws = row.workstream.trim();
    const head: Line[] = ws && ws !== last ? [{ kind: "group", title: ws }] : [];
    if (ws) last = ws;
    return [...head, { kind: "item", row, n }];
  });
}

const itemsOf = (r: GanttRow): GanttItem[] => [r, ...(r.items ?? [])];

/** An item's first day and the day after its last; a milestone is a point. */
function daysOf(it: GanttItem, lo: number): [number, number] {
  const s0 = parseDay(it.start);
  const s = Number.isFinite(s0) ? s0 : lo;
  const e = parseDay(it.end ?? it.start);
  return it.kind === "milestone" ? [s, s] : [s, (Number.isFinite(e) ? Math.max(e, s) : s) + DAY_MS];
}

/** The timeline: an explicit range from its first day through its last, else whole months around the items. */
function spanOf(state: GanttState): [number, number] {
  const days = state.rows.flatMap(itemsOf).filter((it) => it.kind !== "none").map((it) => daysOf(it, NaN));
  const firsts = days.map((d) => d[0]).filter(Number.isFinite);
  const lasts = days.map((d) => Math.max(d[0], d[1] - DAY_MS)).filter(Number.isFinite);
  const month = (ms: number, n: number) => Date.UTC(new Date(ms).getUTCFullYear(), new Date(ms).getUTCMonth() + n, 1);
  const anchor = parseDay(state.today);
  const fallback = Number.isFinite(anchor) ? anchor : Date.UTC(new Date().getUTCFullYear(), 0, 1);
  const a = parseDay(state.rangeStart);
  const b = parseDay(state.rangeEnd);
  const lo = Number.isFinite(a) ? a : month(firsts.length ? Math.min(...firsts) : fallback, 0);
  const hi = Number.isFinite(b) ? b + DAY_MS : month(lasts.length ? Math.max(...lasts) : lo, 1);
  return [lo, Math.max(hi, lo + DAY_MS)];
}

const showsDates = (it: GanttItem) => it.dates ?? (it.kind === "milestone" || it.kind === "bracket");
const datesText = (it: GanttItem, [s, e]: [number, number], day: (ms: number) => string) =>
  it.kind === "milestone" ? day(s) : `${day(s)} - ${day(e - DAY_MS)}`;

/** An item's height in bars: arrows and run-on bars are two, the rest one. */
const barsOf = (it: GanttItem, runsOn: boolean) =>
  it.kind === "none" ? 0 : it.kind === "arrow" || (it.kind === "bar" && runsOn) ? 2 : 1;

type Placed = { it: GanttItem; k: number; x0: number; x1: number; days: [number, number]; runsOn: boolean; drop: boolean };

/** The date lines: today first, each with its caption when it has one. */
function dateLines(state: GanttState) {
  const day = dateCaption(state);
  const today = parseDay(state.today);
  const lines = (state.dateLines ?? []).map((d) => {
    const ms = parseDay(d.date);
    return { ms, label: d.label === true ? day(ms) : d.label?.trim() || undefined, color: d.color ?? COLORS.ink };
  });
  if (Number.isFinite(today))
    lines.unshift({ ms: today, label: state.todayLabel?.trim() || day(today), color: COLORS.ink });
  return lines.filter((l) => Number.isFinite(l.ms));
}

/** The layout at font size fs; `fits` says whether every row got the height its contents need. */
function layoutAt(state: GanttState, fs: number, tight: boolean, floor: number) {
  const { widthPt: W, heightPt: H } = state;
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const lh = lineHeight(fs);
  const bar = em(fs, SPACE.bar);
  const plain: TextStyle = { size: fs };
  const bold: TextStyle = { size: fs, bold: true };
  const lines = linesOf(state.rows);
  const indent = (l: Line) => (l.kind === "item" && l.row.workstream.trim() ? gap : 0);
  const lineOf = (task: string) => lines.findIndex((l) => l.kind === "item" && l.row.task === task);
  const brackets = (state.ownerBrackets ?? []).flatMap((b) => {
    const [i, j] = [lineOf(b.from), lineOf(b.to)];
    return i < 0 || j < 0 ? [] : [{ label: b.label, from: Math.min(i, j), to: Math.max(i, j) }];
  });
  const covered = (i: number) => brackets.some((b) => i >= b.from && i <= b.to);
  const showOwner = state.showOwner ?? (brackets.length > 0 || state.rows.some((r) => r.owner?.trim()));
  const showStatus = state.showHarveyBalls ?? state.rows.some((r) => r.progress !== undefined);
  const ball = em(fs, SPACE.swatch);
  const tag = bar + pad;

  // Columns: measured one-line widths. The side columns share what the timeline leaves them fairly: each gets its
  // width or an equal share of what is left, whichever is less; text wraps into what it gets.
  const want = {
    label: Math.max(lineWidth("Activity", bold), ...lines.map((l) => (l.kind === "group" ? lineWidth(l.title, bold) : indent(l) + lineWidth(l.row.task, plain)))),
    owner: showOwner
      ? Math.max(lineWidth("Responsible", bold), ...state.rows.map((r) => lineWidth(r.owner ?? "", plain)), ...brackets.map((b) => tag + lineWidth(b.label, plain)))
      : 0,
    status: showStatus ? Math.max(lineWidth("Status", bold), ball) : 0,
  };
  const gaps = gap * (1 + Number(showOwner) + Number(showStatus));
  // No column is narrower than its longest word at the smallest font step.
  const small = (s: TextStyle) => ({ ...s, size: floor });
  const word = (texts: string[], s: TextStyle) => Math.max(0, ...texts.flatMap((t) => t.split(/\s+/)).map((w) => lineWidth(w, small(s))));
  const least = {
    label: Math.max(word(["Activity", ...lines.map((l) => (l.kind === "group" ? l.title : ""))], bold), ...lines.map((l) => (l.kind === "item" ? indent(l) + word([l.row.task], plain) : 0))),
    owner: Math.max(word(["Responsible"], bold), word(state.rows.map((r) => r.owner ?? ""), plain)),
    status: want.status,
  };
  const cols = ["label", "owner", "status"] as const;
  const [labelW, ownerW, statusW] = tracks(cols.map((c) => ({ min: Math.min(least[c], want[c]), want: want[c] })), Math.max(0, W * (1 - SPACE.plotShare) - gaps)) as [number, number, number];
  const statusX = W - statusW;
  const ownerX = (showStatus ? statusX - gap : W) - ownerW;
  const time = { left: labelW + gap, right: (showOwner ? ownerX : showStatus ? statusX : W + gap) - gap };
  const [lo, hi] = spanOf(state);
  const axis = timeAxis(lo, hi, time.right - time.left, (n) => lineWidth(n, bold), 2 * pad, {
    units: state.scale,
    weekStart: state.weekStart,
    locale: (state as ChartCommon).locale,
  });
  const x = scale(axis.domain, time.left, time.right);

  // Bands top to bottom: calendar tiers, shade brackets on top, body, captions under the body.
  const tierH = lh + 2 * pad;
  const header = Math.max(1, axis.tiers.length) * tierH;
  const shades = (state.shading ?? []).flatMap((s) => {
    const [a, b] = [parseDay(s.start), parseDay(s.end) + DAY_MS];
    return Number.isFinite(a) && Number.isFinite(b) && b > lo && a < hi ? [{ ...s, a: Math.max(a, lo), b: Math.min(b, hi) }] : [];
  });
  const marked = dateLines(state).filter((d) => d.ms >= lo && d.ms <= hi);
  const band = 2 * pad + bar + lh;
  const topH = shades.some((s) => s.bracket === "top") ? band : 0;
  const footH = marked.some((d) => d.label) || shades.some((s) => s.bracket === true) ? band : 0;
  const body = rectAt(0, header + topH, W, Math.max(0, H - header - topH - footH));

  // Items: clipped to the timeline; one that overlaps an earlier item on its row drops half a bar behind it.
  const placed = lines.map((l) =>
    l.kind === "group"
      ? []
      : itemsOf(l.row).flatMap((it, k, all): Placed[] => {
          if (it.kind === "none") return [];
          const days = daysOf(it, lo);
          const [s, e] = days;
          if (e < lo || s > hi || (it.kind !== "milestone" && (e === lo || s === hi))) return [];
          const [x0, x1] = [x.map(Math.max(s, lo)), x.map(Math.min(e, hi))];
          const drop = all.slice(0, k).some((o) => {
            const [os, oe] = daysOf(o, lo);
            return o.kind !== "none" && os < e && s < oe;
          });
          return [{ it, k, x0, x1, days, runsOn: e > hi, drop }];
        }),
  );
  const markH = (p: Placed) => barsOf(p.it, p.runsOn) * bar + (p.drop ? bar / 2 : 0);
  const blockOf = (ps: Placed[]) => {
    const marks = Math.max(0, ...ps.map(markH));
    return { marks, block: marks + (ps.some((p) => showsDates(p.it)) ? pad + lh : 0) };
  };
  const textH = (l: Line, i: number) =>
    l.kind === "group"
      ? cellText(l.title, bold, labelW, floor).height
      : Math.max(
          cellText(l.row.task, plain, labelW - indent(l), floor).height,
          showOwner && !covered(i) && l.row.owner ? cellText(l.row.owner, plain, ownerW, floor).height : 0,
        );
  // A row's need: its text, its marks and, unless tight, the captions under them.
  const need = lines.map((l, i) => {
    const { marks, block } = blockOf(placed[i]!);
    return Math.max(lh, textH(l, i), tight ? marks : block, showStatus ? ball : 0) + 2 * pad;
  });
  const total = need.reduce((a, b) => a + b, 0);
  const tallest = Math.max(0, ...need);
  const heights =
    tallest * lines.length <= body.height
      ? lines.map(() => body.height / lines.length)
      : total <= body.height
        ? need.map((h) => h + (body.height - total) / lines.length)
        : tracks(need.map((want) => ({ min: 0, want })), body.height);
  const tops = heights.map((_h, i) => body.top + heights.slice(0, i).reduce((a, b) => a + b, 0));
  const rows = lines.map((l, i) => {
    const r = rectAt(0, tops[i]!, W, heights[i]!);
    const { marks, block } = blockOf(placed[i]!);
    return { line: l, rect: r, cy: r.top + (r.height >= block ? (r.height - block) / 2 + marks / 2 : r.height / 2), items: placed[i]! };
  });
  return {
    fs, pad, gap, lh, bar, plain, bold, W, H, lo, hi, axis, x, time, tierH, header, topH, footH, body, rows,
    floor, labelW, ownerX, ownerW, statusX, showOwner, showStatus, ball, brackets, covered, indent, shades, marked, tag,
    fits: total <= body.height * (1 + EPS),
  };
}

type Layout = ReturnType<typeof layoutAt>;

/**
 * The largest step of the font's shrink ladder at which every row fits with room for its captions, else without
 * (captions then go beside their items); at the smallest step rows share what there is.
 */
function ganttLayout(given: GanttState): Layout {
  const state = { ...given, rows: resolveAnchors(given.rows) };
  const sizes = sizesFor(fontSizeOf(state));
  const floor = sizes.at(-1)!;
  for (const tight of [false, true])
    for (const fs of sizes) {
      const l = layoutAt(state, fs, tight, floor);
      if (l.fits) return l;
    }
  return layoutAt(state, floor, true, floor);
}

/** An item's ends where connectors attach, at its row's bar line. */
function endsOf(p: Placed, l: Layout): [number, number] {
  return p.it.kind === "milestone" ? [p.x0 - l.bar / 2, p.x0 + l.bar / 2] : [p.x0, p.x1];
}

/** Where a universal connector can attach: the start and end of every item on every row. */
export function ganttPoints(state: GanttState): ConnectPoint[] {
  const l = ganttLayout(state);
  const named = new Map<string, number>();
  for (const r of state.rows) named.set(r.task, (named.get(r.task) ?? 0) + 1);
  return l.rows.flatMap(({ line, cy, items }) => {
    if (line.kind === "group") return [];
    const { task } = line.row;
    return items.flatMap((p) => {
      const [a, b] = endsOf(p, l);
      const y = cy + (p.drop ? l.bar / 2 : 0);
      // `row:N:K` is always unique; a task name alone names its row's own item when no other row shares it.
      const ids = [ITEM_KEY(line.n, p.k), ...(p.k === 0 && named.get(task) === 1 ? [task] : [])];
      const label = `${task || `Row ${line.n + 1}`}${p.k ? ` #${p.k + 1}` : ""}`;
      return ids.flatMap((id) => [
        { id: `${id}|start`, label: `${label} · start`, x: a, y },
        { id: `${id}|end`, label: `${label} · end`, x: b, y },
      ]);
    });
  });
}

const rule = (x0: number, y0: number, x1: number, y1: number, role: string, stroke: Stroke, obstacle: Mark["obstacle"] = "none"): Mark =>
  ({ kind: "line", role, seg: [{ x: x0, y: y0 }, { x: x1, y: y1 }], stroke, obstacle });

const shape = (role: string, rect: Rect, fill: string | undefined, key?: string, extra: Partial<Extract<Mark, { kind: "rect" }>> = {}): Mark =>
  ({ kind: "rect", role, key, rect, fill, ...extra });

/** A bracket under a span (or over it, when `up`), with a pointer out of its middle; `y` is its open edge. */
function bracketMarks(x0: number, x1: number, y: number, th: number, key: string, color: string, up = false, curly = false): Mark[] {
  const w = x1 - x0;
  const cx = (x0 + x1) / 2;
  const dir = up ? -1 : 1;
  const t = curly ? 2 * th : th;
  const body = shape("bracket", rectAt(cx - t / 2, y + (dir * t) / 2 - w / 2, t, w), undefined, key, {
    preset: curly ? "RightBrace" : "RightBracket",
    rotation: up ? -QUARTER_TURN : QUARTER_TURN,
    adjustments: curly ? undefined : [0],
    stroke: { color, weight: STROKE.axis },
  });
  if (curly) return [body];
  const tip = shape("pointer", rectAt(cx - th, up ? y - 2 * th : y + th, 2 * th, th), color, key, {
    preset: "Triangle",
    rotation: up ? 0 : 2 * QUARTER_TURN,
  });
  return [body, tip];
}

/** A label's candidates beside a mark, in the order of `sides`, each shape tried; above and below also slide sideways. */
function besideSpec(id: string, text: string, key: string, mark: Rect, room: Rect, fs: number, floor: number, sides: ("below" | "above" | "right" | "left")[]): LabelSpec {
  const step = em(fs, SPACE.pad);
  const shapes = labelShapes(text, { size: fs }).filter((s) => s.size >= floor * (1 - EPS));
  const candidates = shapes.flatMap((s) =>
    sides.flatMap((side, rank): Candidate[] => {
      const c = beside(mark, s, side, fs, em(fs, LABEL_COST.rank * rank + LABEL_COST.shape * s.rank));
      return side === "below" || side === "above" ? [...sliding(c, -s.width / 2, 0, step), ...sliding(c, s.width / 2, 0, step)] : [c];
    }),
  );
  const home = candidates[0]?.box;
  return { id, text, key, role: "caption", color: COLORS.ink, candidates: candidates.filter((c) => contains(room, c.box)), home };
}

/** Text wrapped into a column: the largest shrink step, not under `floor`, at which it fits; else at the floor. */
function cellText(text: string, style: TextStyle, width: number, floor: number, height = Infinity) {
  const m = fit(text, style, width * (1 + EPS), Infinity, height * (1 + EPS));
  return m && m.size >= floor * (1 - EPS) ? m : measure(text, { ...style, size: floor }, width);
}

/** A label in a table cell: the largest shrink step at which it wraps inside, centred vertically. */
function cellSpec(id: string, text: string, style: TextStyle, cell: Rect, align: "left" | "center", role: string, floor: number, key?: string): LabelSpec {
  const f = cellText(text, style, cell.width, floor, cell.height);
  const m = f.width <= cell.width * (1 + EPS) && f.height <= cell.height * (1 + EPS) ? f : null;
  const left = (w: number) => (align === "left" ? cell.left : cell.left + (cell.width - w) / 2);
  const candidates: Candidate[] = m ? [{ box: rectAt(left(m.width), cell.top + (cell.height - m.height) / 2, m.width, m.height), text: m, align, cost: 0 }] : [];
  return { id, text, key, role, color: COLORS.ink, bold: style.bold, candidates, home: cell };
}

/** The Gantt chart as a scene. */
export function ganttScene(state: GanttState): Scene {
  const l = ganttLayout(state);
  const day = dateCaption(state);
  const { fs, pad, bar, W, H, body, time, x } = l;
  const marks: Mark[] = [];
  const specs: LabelSpec[] = [];
  const thin: Stroke = { color: COLORS.ink, weight: STROKE.grid };
  const axisStroke: Stroke = { color: COLORS.ink, weight: STROKE.axis };

  // Shading and the time grid behind everything.
  for (const s of l.shades) marks.push(shape("shade", rectAt(x.map(s.a), body.top, x.map(s.b) - x.map(s.a), body.height), s.color ?? COLORS.shade, undefined, { obstacle: "none" }));
  for (const t of x.ticks) if (t > l.lo) marks.push(rule(x.map(t), body.top, x.map(t), bottom(body), "grid", { color: COLORS.grid, weight: STROKE.grid }));

  // Calendar: one row per tier, each cell named by the longest name that fits it.
  l.axis.tiers.forEach((tier, i) => {
    const top = i * l.tierH;
    for (const c of tier.cells) {
      const [x0, x1] = [x.map(c.start), x.map(c.end)];
      if (c.start > l.lo) marks.push(rule(x0, top, x0, top + l.tierH, "calendar-rule", thin));
      const name = c.names.find((n) => lineWidth(n, l.bold) + 2 * pad <= x1 - x0);
      if (name)
        marks.push({ kind: "text", role: "calendar", box: rectAt(x0 + pad, top + pad, lineWidth(name, l.bold), l.lh), lines: [name], style: { size: fs, bold: true, color: COLORS.ink, align: "left" } });
    }
    if (i) marks.push(rule(time.left, top, time.right, top, "calendar-rule", thin));
  });
  const titleRow = rectAt(0, l.header - l.tierH, W, l.tierH);
  const titles: [string, number, number, "left" | "center"][] = [["Activity", 0, l.labelW, "left"]];
  if (l.showOwner) titles.push(["Responsible", l.ownerX, l.ownerW, "left"]);
  if (l.showStatus) titles.push(["Status", l.statusX, W - l.statusX, "center"]);
  for (const [t, left, w, align] of titles) specs.push(cellSpec("title:" + t, t, l.bold, { ...titleRow, left, width: w }, align, "column-title", l.floor));
  marks.push(rule(0, l.header, W, l.header, "header-rule", axisStroke), rule(0, bottom(body), W, bottom(body), "header-rule", axisStroke));

  // Rows: labels in their cells, items on the timeline with their captions inside the row.
  l.rows.forEach(({ line, rect, cy, items }, i) => {
    const cell = (left: number, width: number) => ({ ...rect, left, width });
    if (line.kind === "group") {
      if (i) marks.push(rule(0, rect.top, W, rect.top, "group-rule", thin));
      specs.push(cellSpec("group:" + i, line.title, l.bold, cell(0, l.labelW), "left", "group", l.floor));
      return;
    }
    const { row, n } = line;
    const ind = l.indent(line);
    specs.push(cellSpec("task:" + i, row.task, l.plain, cell(ind, l.labelW - ind), "left", "task", l.floor));
    if (l.showOwner && !l.covered(i) && row.owner) specs.push(cellSpec("owner:" + i, row.owner, l.plain, cell(l.ownerX, l.ownerW), "left", "owner", l.floor));
    if (l.showStatus && row.progress !== undefined)
      marks.push(...harveyBall({ x: l.statusX + (W - l.statusX) / 2, y: rect.top + rect.height / 2 }, Math.min(l.ball, rect.height) / 2, row.progress, COLORS.ink));
    if (row.separator) marks.push(rule(0, bottom(rect), W, bottom(rect), "separator", thin));
    const room = cell(time.left, time.right - time.left);
    // Dropped items first, so they sit behind.
    for (const p of [...items.filter((q) => q.drop), ...items.filter((q) => !q.drop)]) {
      const key = ITEM_KEY(n, p.k);
      const y = cy + (p.drop ? bar / 2 : 0);
      const [item, box] = itemMarks(p, y, key, state, l);
      marks.push(...item);
      if (showsDates(p.it)) specs.push(besideSpec("dates:" + key, datesText(p.it, p.days, day), key, box, room, fs, l.floor, ["below", "right", "left"]));
      const name = p.it.barLabel?.trim();
      if (name) specs.push(besideSpec("name:" + key, name, key, box, room, fs, l.floor, ["right", "left", "below"]));
    }
  });

  // Owner brackets: an upright bracket over their rows, pointing at the label.
  l.brackets.forEach((b, i) => {
    const [r0, r1] = [l.rows[b.from]!.rect, l.rows[b.to]!.rect];
    const [top, end] = [r0.top + pad, bottom(r1) - pad];
    const key = "owner-bracket:" + i;
    const mid = (top + end) / 2;
    marks.push(
      shape("bracket", rectAt(l.ownerX, top, bar / 2, end - top), undefined, key, { preset: "RightBracket", adjustments: [0], stroke: axisStroke }),
      shape("pointer", rectAt(l.ownerX + bar / 2, mid - bar / 2, bar, bar / 2), COLORS.ink, key, { preset: "Triangle", rotation: QUARTER_TURN }),
    );
    specs.push(cellSpec(key, b.label, l.plain, rectAt(l.ownerX + l.tag, top, l.ownerW - l.tag, end - top), "left", "owner", l.floor, key));
  });

  // Shade brackets, under the body or over it, with their dates.
  const foot = rectAt(0, bottom(body), W, l.footH);
  const over = rectAt(0, l.header, W, l.topH);
  l.shades.forEach((s, i) => {
    if (!s.bracket) return;
    const up = s.bracket === "top";
    const key = "shade:" + i;
    const [x0, x1] = [x.map(s.a), x.map(s.b)];
    const y = up ? body.top - pad : bottom(body) + pad;
    marks.push(...bracketMarks(x0, x1, y, bar / 2, key, COLORS.ink, up));
    const box = rectAt(x0, up ? y - bar : y, x1 - x0, bar);
    specs.push(besideSpec(key, `${day(s.a)} - ${day(s.b - DAY_MS)}`, key, box, up ? over : foot, fs, l.floor, [up ? "above" : "below"]));
  });

  // Date lines over the body; a labelled one points at its caption under the chart.
  const datelines: Mark[] = [];
  l.marked.forEach((d, i) => {
    const at = x.map(d.ms);
    const key = "date-line:" + i;
    datelines.push({ ...rule(at, body.top, at, bottom(body), "date-line", { color: d.color, weight: STROKE.heavy, dash: "longDash" }, "soft"), key, breaks: true });
    if (!d.label) return;
    const tip = rectAt(at - bar / 2, bottom(body) + pad, bar, bar);
    marks.push(shape("pointer", tip, d.color, key, { preset: "Triangle" }));
    specs.push(besideSpec(key, d.label, key, tip, foot, fs, l.floor, ["below"]));
  });

  const placement = place(specs, [...marks, ...datelines], rectAt(0, 0, W, H), fs);
  marks.push(...breakUnder(datelines, placement));
  marks.push(...labelMarks(placement));
  return { width: W, height: H, marks, dropped: placement.dropped };
}

/** An item's marks at bar line y, and the box its captions sit beside. */
function itemMarks(p: Placed, y: number, key: string, state: GanttState, l: Layout): [Mark[], Rect] {
  const { bar } = l;
  const { it, x0, x1 } = p;
  const color = it.color ?? (it.kind === "milestone" ? state.milestoneColor : it.kind === "summary" ? state.summaryColor : state.accentColor) ?? COLORS.ink;
  const w = Math.max(x1 - x0, bar / 2);
  const span = (h: number) => rectAt(x0, y - h / 2, w, h);
  switch (it.kind) {
    case "milestone": {
      const r = rectAt(x0 - bar / 2, y - bar / 2, bar, bar);
      return [[shape("milestone", r, color, key, { preset: "Triangle" })], r];
    }
    case "summary": {
      const r = span(bar);
      const tri = (cx: number) => shape("summary", rectAt(cx - bar / 2, r.top, bar, bar), color, key, { preset: "Triangle", rotation: 2 * QUARTER_TURN });
      return [[shape("summary", span(bar / 2), color, key), tri(x0), tri(x0 + w)], rectAt(x0 - bar / 2, r.top, w + bar, bar)];
    }
    case "arrow": {
      const r = span(2 * bar);
      return [[shape("arrow", r, PROCESS, key, { preset: "HomePlate", stroke: { color: COLORS.ink, weight: STROKE.axis } })], r];
    }
    case "bracket": {
      const r = span(bar);
      return [bracketMarks(x0, x0 + w, r.top, bar / 2, key, color, false, it.bracketStyle === "curly"), r];
    }
    default: {
      if (p.runsOn) {
        const r = span(2 * bar);
        return [[shape("bar", r, color, key, { preset: "RightArrow" })], r];
      }
      const r = span(bar);
      if (it.style !== "dashed") return [[shape("bar", r, color, key)], r];
      const h = STROKE.heavy / 2;
      return [[shape("bar", rectAt(r.left + h, r.top + h, r.width - 2 * h, r.height - 2 * h), COLORS.paper, key, { stroke: { color, weight: STROKE.heavy, dash: "dash" } })], r];
    }
  }
}

export function insertGanttRow(state: GanttState, index: number, row: GanttRow): GanttState {
  const rows = [...state.rows];
  rows.splice(Math.max(0, Math.min(rows.length, index)), 0, row);
  return { ...state, rows };
}

/** Deletes the row at `index`. */
export function deleteGanttRow(state: GanttState, index: number): GanttState {
  return { ...state, rows: state.rows.filter((_, i) => i !== index) };
}

/** Moves a row to a new position, as dragging a row's handle does. */
export function moveGanttRow(state: GanttState, from: number, to: number): GanttState {
  const rows = [...state.rows];
  const [row] = rows.splice(from, 1);
  if (row) rows.splice(Math.max(0, Math.min(rows.length, to)), 0, row);
  return { ...state, rows };
}

export function renderGantt(slide: Slide, state: GanttState): void {
  emit(ganttScene(state), slide);
}

export const ganttComponent: PptxComponent<GanttState> = {
  type: "reducto.gantt",
  fallback: (state) =>
    chartFallback(state, (slide) => {
      const frame = slide.shapes.addGeometricShape("Rectangle", { left: 0, top: 0, width: state.widthPt, height: state.heightPt });
      frame.fill.clear();
      frame.lineFormat.visible = false;
      renderGantt(slide, state);
    }),
};
