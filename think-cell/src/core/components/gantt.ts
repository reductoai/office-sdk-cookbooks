import { groupFallback, type PptxComponent } from "@reductoai/pptx/components";
import { addHarveyBall } from "./primitives.ts";
import {
  chartFallback,
  type ConnectPoint,
  type Datasheet,
  addLabel,
  fitText,
  wrapLines,
  fontSizeOf,
  textWidth,
} from "./shared.ts";

/** think-cell's Gantt items: bar, milestone, summary bar, process arrow and bracket. */
export type GanttRowKind = "bar" | "milestone" | "summary" | "arrow" | "bracket";

export type GanttRow = {
  /** Workstream / phase group name. Adjacent rows with the same workstream share a header. */
  workstream: string;
  task: string;
  kind: GanttRowKind;
  /** ISO date `YYYY-MM-DD`. */
  start: string;
  /** ISO date `YYYY-MM-DD` (defaults to `start` for milestones). */
  end?: string;
  /** Optional bar label override (defaults to `task` or formatted date for milestones). */
  barLabel?: string;
  /** Whether the item shows its date (milestones by default) or date range (other items on request). */
  dates?: boolean;
  /** Optional completion fraction `0..1` (drawn as progress fill + Harvey ball). */
  progress?: number;
  /** Optional owner / accountable team shown in the right-hand column. */
  owner?: string;
  /** Optional color override for this row's bar/milestone. */
  color?: string;
  /** Edges pinned to another task's edge (`Task|start` or `Task|end`): they follow it when it moves. */
  anchor?: { start?: string; end?: string };
};

export type GanttState = {
  widthPt: number;
  heightPt: number;
  /** Label font size in points (think-cell's Font Size; 14 by default). */
  fontSize?: number;
  /** Optional explicit timeline bounds (`YYYY-MM-DD`); auto-derived from rows if omitted. */
  rangeStart?: string;
  rangeEnd?: string;
  /** Optional vertical "Today" reference date (`YYYY-MM-DD`). */
  today?: string;
  todayLabel?: string;
  /** Show the right-hand Owner column (default true if any row has an owner). */
  showOwner?: boolean;
  /** Show the right-hand Harvey Ball status column (default true if any row has progress). */
  showHarveyBalls?: boolean;
  accentColor: string;
  summaryColor: string;
  milestoneColor: string;
  rows: GanttRow[];
  /** think-cell's shaded date ranges (holidays, freeze periods) behind every row; ISO dates, end inclusive. */
  shading?: { start: string; end: string; color?: string }[];
  datasheet?: Datasheet;
};

export const DEFAULT_GANTT: GanttState = {
  widthPt: 864,
  heightPt: 392,
  rangeStart: "2026-01-01",
  rangeEnd: "2026-09-30",
  today: "2026-04-15",
  todayLabel: "Today",
  showOwner: true,
  showHarveyBalls: true,
  accentColor: "#1E3A5F",
  summaryColor: "#0F172A",
  milestoneColor: "#B91C1C",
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

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const DAY_MS = 86_400_000;
const INK = "#000000";
const GRID = "#7F7F7F";

function parseIsoDate(iso: string | undefined): number {
  if (!iso) return NaN;
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso.trim());
  if (!m) return Date.parse(iso);
  return Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

const isoOf = (ms: number) => new Date(ms).toISOString().slice(0, 10);

/** Rows with every anchored edge moved to the date of the edge it follows; a cycle keeps its own dates. */
export function resolveAnchors(rows: GanttRow[]): GanttRow[] {
  const byTask = new Map(rows.map((r, i) => [r.task, i]));
  const out = rows.map((r) => ({ ...r }));
  const edge = (ref: string, seen: Set<number>): string | undefined => {
    const cut = ref.lastIndexOf("|");
    const i = byTask.get(cut < 0 ? ref : ref.slice(0, cut));
    if (i === undefined || seen.has(i)) return undefined;
    const r = settle(i, new Set(seen).add(i));
    const ms = parseIsoDate(ref.slice(cut + 1) === "start" ? r.start : (r.end ?? r.start));
    return Number.isFinite(ms) ? isoOf(ms) : undefined;
  };
  const done = new Set<number>();
  const settle = (i: number, seen: Set<number>): GanttRow => {
    const r = out[i]!;
    if (done.has(i) || !r.anchor) return r;
    const start = r.anchor.start ? edge(r.anchor.start, seen) : undefined;
    const end = r.anchor.end ? edge(r.anchor.end, seen) : undefined;
    if (start) r.start = start;
    if (r.kind === "milestone") r.end = undefined;
    else if (end) r.end = end;
    done.add(i);
    return r;
  };
  out.forEach((_, i) => settle(i, new Set([i])));
  return out;
}

/** think-cell's milestone date caption: M/D/YY. */
export function fmtShortDate(ms: number): string {
  const d = new Date(ms);
  return `${d.getUTCMonth() + 1}/${d.getUTCDate()}/${String(d.getUTCFullYear() % 100).padStart(2, "0")}`;
}

type MonthBand = { year: number; month: number; startMs: number; endMs: number };

function buildMonths(startMs: number, endMs: number): MonthBand[] {
  const d0 = new Date(startMs);
  let y = d0.getUTCFullYear();
  let m = d0.getUTCMonth();
  const out: MonthBand[] = [];
  for (let guard = 0; guard < 60; guard++) {
    const s = Date.UTC(y, m, 1);
    const e = Date.UTC(y, m + 1, 1);
    if (s >= endMs && out.length > 0) break;
    out.push({ year: y, month: m, startMs: s, endMs: e });
    m++;
    if (m === 12) {
      m = 0;
      y++;
    }
  }
  return out;
}

type Slide = Parameters<Parameters<typeof groupFallback>[0]>[0];

function rule(
  slide: Slide,
  box: { left: number; top: number; width: number; height: number },
  color: string,
  weight: number,
  dash?: "dash" | "sysDot",
) {
  const line = slide.shapes.addLine("Straight", box);
  line.lineFormat.color = color;
  line.lineFormat.weight = weight;
  if (dash) line.lineFormat.presetDash = dash;
  return line;
}

type VisualRow = { kind: "group"; title: string } | { kind: "item"; row: GanttRow };

function visualRows(rows: GanttRow[]): VisualRow[] {
  const out: VisualRow[] = [];
  let lastGroup = "";
  for (const row of rows) {
    const ws = row.workstream.trim();
    if (ws && ws !== lastGroup) {
      out.push({ kind: "group", title: ws });
      lastGroup = ws;
    }
    out.push({ kind: "item", row });
  }
  return out;
}

function timelineSpan(state: GanttState): { start: number; end: number; months: MonthBand[] } {
  const starts = state.rows.map((r) => parseIsoDate(r.start)).filter(Number.isFinite);
  const ends = state.rows.map((r) => parseIsoDate(r.end ?? r.start)).filter(Number.isFinite);
  const rawMin = parseIsoDate(state.rangeStart);
  const rawMax = parseIsoDate(state.rangeEnd);
  const minMs = Number.isFinite(rawMin)
    ? rawMin
    : starts.length > 0
      ? Math.min(...starts)
      : Date.UTC(2026, 0, 1);
  const maxMs = Number.isFinite(rawMax)
    ? rawMax
    : ends.length > 0
      ? Math.max(...ends)
      : minMs + 180 * DAY_MS;
  const months = buildMonths(minMs, Math.max(maxMs, minMs + 28 * DAY_MS));
  return { start: months[0]!.startMs, end: months[months.length - 1]!.endMs, months };
}

type CalendarGeom = {
  fs: number;
  timeX: number;
  tierH: number;
  bodyTop: number;
  bodyBottom: number;
};
type Cell = { label: string; x1: number; x2: number };

/** ISO 8601 week number of a UTC day. */
export function isoWeek(ms: number): number {
  const d = new Date(ms);
  const thu = Date.UTC(
    d.getUTCFullYear(),
    d.getUTCMonth(),
    d.getUTCDate() + 3 - ((d.getUTCDay() + 6) % 7),
  );
  return 1 + Math.floor((thu - Date.UTC(new Date(thu).getUTCFullYear(), 0, 1)) / (7 * DAY_MS));
}

/** Group consecutive bands that share a label into one cell. */
function cells(
  bands: { label: string; s: number; e: number }[],
  xOf: (ms: number) => number,
): Cell[] {
  const out: Cell[] = [];
  for (const b of bands) {
    const prev = out[out.length - 1];
    if (prev && prev.label === b.label) prev.x2 = xOf(b.e);
    else out.push({ label: b.label, x1: xOf(b.s), x2: xOf(b.e) });
  }
  return out;
}

/** think-cell's scale: year, month and week for a short span; year and quarter where months get too narrow to name; quarter and month otherwise. */
export function calendarTiers(
  span: { start: number; end: number; months: MonthBand[] },
  xOf: (ms: number) => number,
  fs = 10,
): Cell[][] {
  const m = span.months;
  const monthW = (xOf(span.end) - xOf(span.start)) / Math.max(1, m.length);
  if (m.length > 12 && monthW < textWidth("May", fs) * 1.1 + 2) {
    return [
      cells(
        m.map((b) => ({ label: String(b.year), s: b.startMs, e: b.endMs })),
        xOf,
      ),
      cells(
        m.map((b) => ({ label: `Q${Math.floor(b.month / 3) + 1}`, s: b.startMs, e: b.endMs })),
        xOf,
      ),
    ];
  }
  if (m.length > 4) {
    return [
      cells(
        m.map((b) => ({
          label: `Q${Math.floor(b.month / 3) + 1} ${b.year}`,
          s: b.startMs,
          e: b.endMs,
        })),
        xOf,
      ),
      cells(
        m.map((b) => ({ label: MONTHS[b.month]!, s: b.startMs, e: b.endMs })),
        xOf,
      ),
    ];
  }
  const weeks: { label: string; s: number; e: number }[] = [];
  const first = new Date(span.start);
  let w = Date.UTC(
    first.getUTCFullYear(),
    first.getUTCMonth(),
    first.getUTCDate() - ((first.getUTCDay() + 6) % 7),
  );
  for (; w < span.end; w += 7 * DAY_MS) {
    weeks.push({
      label: String(isoWeek(w)).padStart(2, "0"),
      s: Math.max(w, span.start),
      e: Math.min(w + 7 * DAY_MS, span.end),
    });
  }
  return [
    cells(
      m.map((b) => ({ label: String(b.year), s: b.startMs, e: b.endMs })),
      xOf,
    ),
    cells(
      m.map((b) => ({ label: MONTHS[b.month]!, s: b.startMs, e: b.endMs })),
      xOf,
    ),
    weeks.flatMap((wk) => cells([wk], xOf)),
  ];
}

/** A calendar cell's name, shortened ("Q1 2026" to "Q1", "Jan" to "J") or dropped when the cell is too narrow. */
function cellText(label: string, fs: number, width: number): string | null {
  const short = [label, label.split(" ")[0]!];
  if (/^[A-Za-z]/.test(label) && !/^Q\d/.test(label)) short.push(label[0]!);
  return short.find((t) => textWidth(t, fs) * 1.05 + 1 <= width) ?? null;
}

function drawCalendar(slide: Slide, tiers: Cell[][], geom: CalendarGeom): void {
  const { fs, timeX, tierH, bodyTop, bodyBottom } = geom;
  const weights = tiers.length === 3 ? [0.75, 0.5, 0.25] : [0.75, 0.25];
  tiers.forEach((tier, ti) => {
    for (const c of tier) {
      const text = cellText(c.label, fs, c.x2 - c.x1 - 2);
      if (text)
        addLabel(
          slide,
          text,
          { left: c.x1 + 1, top: ti * tierH, width: Math.max(1, c.x2 - c.x1), height: tierH - 2 },
          { size: fs, color: INK, bold: true, align: "Left", valign: "Bottom", wrap: false },
        );
      if (ti < tiers.length - 1)
        rule(
          slide,
          { left: c.x1, top: (ti + 1) * tierH, width: Math.max(1, c.x2 - c.x1), height: 0 },
          INK,
          0.75,
        );
      if (c.x1 > timeX + 0.5) {
        rule(
          slide,
          { left: c.x1, top: (ti + 1) * tierH, width: 0, height: (tiers.length - ti - 1) * tierH },
          INK,
          0.75,
        );
        rule(
          slide,
          { left: c.x1, top: bodyTop, width: 0, height: bodyBottom - bodyTop },
          ti === tiers.length - 1 ? "#BFBFBF" : GRID,
          weights[ti]!,
        );
      }
    }
  });
}

/** Row heights: an even share, grown for rows whose wrapped label needs more, scaled down to fit. */
function rowHeights(
  rows: VisualRow[],
  avail: number,
  fs: number,
  cols: { labelColW: number; ownerColW: number; showOwner: boolean },
): number[] {
  const base = Math.min(48, Math.max(10, avail / Math.max(1, rows.length)));
  const need = rows.map((vr) => {
    const lines =
      vr.kind === "group"
        ? wrapLines(vr.title, fs, cols.labelColW - 8, true)
        : Math.max(
            wrapLines(vr.row.task, fs, cols.labelColW - 18),
            cols.showOwner && vr.row.owner ? wrapLines(vr.row.owner, fs, cols.ownerColW - 10) : 1,
          );
    return Math.max(base, lines * fs * 1.2 + 4);
  });
  const total = need.reduce((a, b) => a + b, 0);
  const room = Math.max(avail, base * rows.length);
  if (total <= room) return need;
  // Rows that need more give back proportionally; even rows keep their share when they can.
  const extra = need.map((n) => n - base);
  const spare = room - base * rows.length;
  const sumExtra = extra.reduce((a, b) => a + b, 0);
  return spare > 0
    ? need.map((_, i) => base + (extra[i]! * spare) / sumExtra)
    : need.map(() => base);
}

function ganttLayout(given: GanttState) {
  const state = { ...given, rows: resolveAnchors(given.rows) };
  const W = state.widthPt;
  const H = state.heightPt;
  const showOwner = state.showOwner ?? state.rows.some((r) => Boolean(r.owner?.trim()));
  const showHarvey = state.showHarveyBalls ?? state.rows.some((r) => r.progress !== undefined);

  const span = timelineSpan(state);
  const rowCount = visualRows(state.rows).length;
  const fs = Math.min(fontSizeOf(state), Math.max(9, ((H - 60) / Math.max(1, rowCount)) * 0.5));
  // Side columns give way on a narrow chart so the timeline keeps 40% of the width.
  const want = [
    Math.min(260, Math.max(140, W * 0.18 * (fs / 9))),
    showOwner ? 84 * (fs / 9) : 0,
    showHarvey ? 44 * (fs / 9) : 0,
  ];
  const sideRoom = W - Math.min(160, W * 0.4);
  const k = Math.min(1, sideRoom / Math.max(1, want[0]! + want[1]! + want[2]!));
  const [labelColW, ownerColW, harveyColW] = want.map((w) => w * k) as [number, number, number];
  const timeX = labelColW;
  const timeW = Math.max(40, W - labelColW - ownerColW - harveyColW);
  const ownerX = timeX + timeW;
  const harveyX = ownerX + ownerColW;
  const xOf = (ms: number) =>
    timeX +
    Math.max(0, Math.min(1, (ms - span.start) / Math.max(1, span.end - span.start))) * timeW;

  const todayMs = parseIsoDate(state.today);
  const hasToday = Number.isFinite(todayMs) && todayMs >= span.start && todayMs <= span.end;
  const rows = visualRows(state.rows);
  const tiers = calendarTiers(span, xOf, fs);
  const tierH = fs + 7;
  const headerH = tierH * tiers.length;
  const upperH = headerH - tierH;
  const lowerH = tierH;
  const footerH = hasToday ? fs * 2 + 10 : 2;
  const rowHs = rowHeights(rows, H - headerH - footerH, fs, { labelColW, ownerColW, showOwner });
  const rowH = Math.min(...rowHs, 48);
  const bodyTop = headerH;
  const rowTops = rowHs.map((_, i) => bodyTop + rowHs.slice(0, i).reduce((a, b) => a + b, 0));
  const bodyBottom = bodyTop + rowHs.reduce((a, b) => a + b, 0);
  return {
    ...{
      fs,
      span,
      rows,
      rowH,
      rowHs,
      rowTops,
      upperH,
      lowerH,
      bodyTop,
      bodyBottom,
      todayMs,
      hasToday,
      xOf,
      tiers,
      tierH,
    },
    ...{ labelColW, timeX, timeW, ownerX, ownerColW, harveyX, harveyColW, showOwner, showHarvey },
  };
}

/** A row's bar ends, or a milestone's left and right tips, in the Gantt's own points. */
function rowEnds(r: GanttRow, l: ReturnType<typeof ganttLayout>): [number, number] {
  const sMs = parseIsoDate(r.start);
  const eMs = parseIsoDate(r.end ?? r.start);
  const x1 = l.xOf(Number.isFinite(sMs) ? sMs : l.span.start);
  const x2 = l.xOf(Number.isFinite(eMs) ? Math.max(eMs, sMs) : l.span.start);
  if (r.kind === "milestone") {
    const d = Math.min(l.fs, l.rowH * 0.5);
    return [x1 - d / 2, x1 + d / 2];
  }
  return [x1, x1 + Math.max(r.kind === "bar" ? 3 : 6, x2 - x1)];
}

/** Where a universal connector can attach: the start and end of each bar and milestone. */
export function ganttPoints(state: GanttState): ConnectPoint[] {
  const l = ganttLayout(state);
  return l.rows.flatMap((vr, ri) => {
    if (vr.kind === "group") return [];
    const y = l.rowTops[ri]! + l.rowHs[ri]! / 2;
    const [a, b] = rowEnds(vr.row, l);
    const task = vr.row.task;
    return [
      { id: `${task}|start`, label: `${task} · start`, x: a, y },
      { id: `${task}|end`, label: `${task} · end`, x: b, y },
    ];
  });
}

/** Draws a think-cell Gantt: white ground, black rules, a two-level calendar scale and thin flat bars. */
/** Shaded date ranges as light bands across the body, clipped to the visible span. */
function drawShading(slide: Slide, state: GanttState, l: ReturnType<typeof ganttLayout>): void {
  for (const r of state.shading ?? []) {
    const s = Math.max(l.span.start, parseIsoDate(r.start));
    const e = Math.min(l.span.end, parseIsoDate(r.end) + DAY_MS);
    if (!(e > s)) continue;
    const band = slide.shapes.addGeometricShape("Rectangle", {
      left: l.xOf(s),
      top: l.bodyTop,
      width: l.xOf(e) - l.xOf(s),
      height: l.bodyBottom - l.bodyTop,
    });
    band.fill.setSolidColor(r.color ?? "#EDEDED");
    band.lineFormat.visible = false;
  }
}

export function renderGantt(slide: Slide, state: GanttState): void {
  const W = state.widthPt;
  const accent = state.accentColor || "#1E3A5F";
  const summaryColor = state.summaryColor || INK;
  const l = ganttLayout(state);
  const { fs, span, rows, upperH, lowerH, bodyTop, bodyBottom, todayMs, hasToday, xOf } = l;
  const { labelColW, timeX, timeW, ownerX, ownerColW, harveyX, harveyColW } = l;
  const { showOwner, showHarvey } = l;

  drawShading(slide, state, l);
  drawCalendar(slide, l.tiers, { fs, timeX, tierH: l.tierH, bodyTop, bodyBottom });

  const headerBox = (left: number, width: number) => ({ left, top: upperH, width, height: lowerH });
  addLabel(slide, "Activity", headerBox(0, labelColW - 6), {
    size: fitText("Activity", fs, labelColW - 6, lowerH),
    color: INK,
    bold: true,
    align: "Left",
    valign: "Bottom",
  });
  if (showOwner) {
    addLabel(slide, "Responsible", headerBox(ownerX + 6, ownerColW - 6), {
      size: fitText("Responsible", fs, ownerColW - 6, lowerH),
      color: INK,
      bold: true,
      align: "Left",
      valign: "Bottom",
    });
  }
  if (showHarvey) {
    addLabel(slide, "Status", headerBox(harveyX, harveyColW), {
      size: fitText("Status", fs, harveyColW, lowerH),
      color: INK,
      bold: true,
      valign: "Bottom",
    });
  }

  rule(slide, { left: 0, top: bodyTop, width: W, height: 0 }, INK, 0.75);
  rule(slide, { left: 0, top: bodyBottom, width: W, height: 0 }, INK, 0.75);
  for (const x of [timeX, ownerX]) {
    rule(slide, { left: x, top: bodyTop, width: 0, height: bodyBottom - bodyTop }, INK, 0.75);
  }

  const inks: Span2[] = [];
  rows.forEach((vr, ri) => {
    const y = l.rowTops[ri]!;
    const rowH = l.rowHs[ri]!;
    if (vr.kind === "group") {
      if (ri > 0) rule(slide, { left: 0, top: y, width: W, height: 0 }, INK, 0.5);
      addLabel(
        slide,
        vr.title,
        { left: 0, top: y, width: labelColW - 6, height: rowH },
        { size: fitText(vr.title, fs, labelColW - 6, rowH), color: INK, bold: true, align: "Left" },
      );
      return;
    }
    drawRow(slide, vr.row, {
      fs,
      y,
      rowH,
      labelColW,
      timeX,
      timeW,
      ownerX,
      ownerColW,
      harveyX,
      harveyColW,
      showOwner,
      showHarvey,
      accent,
      summaryColor,
      span,
      xOf,
      inks,
    });
  });

  if (hasToday) {
    const tx = xOf(todayMs);
    // The today line breaks around the captions it would strike through.
    const cuts = inks
      .filter((k) => k.left - 2 <= tx && tx <= k.right + 2)
      .sort((a, b) => a.top - b.top);
    let from = bodyTop;
    for (const k of [...cuts, { top: bodyBottom + 3, bottom: bodyBottom + 3 }]) {
      if (k.top - from > 2)
        rule(slide, { left: tx, top: from, width: 0, height: k.top - from }, INK, 1, "dash");
      from = Math.max(from, k.bottom);
    }
    const tri = slide.shapes.addGeometricShape("Triangle", {
      left: tx - 4,
      top: bodyBottom + 3,
      width: 8,
      height: 7,
    });
    tri.fill.setSolidColor(INK);
    tri.lineFormat.visible = false;
    addLabel(
      slide,
      state.todayLabel?.trim() || fmtShortDate(todayMs),
      { left: tx - 60, top: bodyBottom + 11, width: 120, height: fs * 1.4 },
      { size: fs, color: INK, valign: "Top" },
    );
  }
}

/** A caption's ink, which the today line steps around. */
type Span2 = { left: number; right: number; top: number; bottom: number };

type RowGeom = {
  fs: number;
  y: number;
  rowH: number;
  labelColW: number;
  timeX: number;
  timeW: number;
  ownerX: number;
  ownerColW: number;
  harveyX: number;
  harveyColW: number;
  showOwner: boolean;
  showHarvey: boolean;
  accent: string;
  summaryColor: string;
  span: { start: number; end: number };
  xOf: (ms: number) => number;
  inks?: Span2[];
};

function drawRow(slide: Slide, r: GanttRow, g: RowGeom): void {
  const { y, rowH } = g;
  const cy = y + rowH / 2;
  addLabel(
    slide,
    r.task,
    { left: r.workstream.trim() ? 10 : 0, top: y, width: g.labelColW - 16, height: rowH },
    { size: fitText(r.task, g.fs, g.labelColW - 16, rowH), color: INK, align: "Left" },
  );

  const sMs = parseIsoDate(r.start);
  const eMs = parseIsoDate(r.end ?? r.start);
  const x1 = g.xOf(Number.isFinite(sMs) ? sMs : g.span.start);
  const x2 = g.xOf(Number.isFinite(eMs) ? Math.max(eMs, sMs) : g.span.start);
  const [left, right] = drawItem(slide, r, g, x1, x2, cy);
  const date = (ms: number) => fmtShortDate(ms);
  const dates =
    r.kind === "milestone"
      ? r.dates !== false
        ? date(sMs)
        : ""
      : r.dates
        ? date(sMs) + "–" + date(Math.max(eMs, sMs))
        : "";
  const caption = [r.barLabel, dates].filter(Boolean).join(" ");
  if (caption) sideLabel(slide, g, caption, right + 4, left - 4);
  drawRowExtras(slide, r, g, cy);
}

/** A caption beside an item: right of it when it fits, else on the roomier side, shrunk to fit. */
function sideLabel(slide: Slide, g: RowGeom, text: string, after: number, before: number): void {
  const need = textWidth(text, g.fs) * 1.04 + 4;
  const roomR = g.timeX + g.timeW - after;
  const roomL = before - g.timeX;
  const right = roomR >= Math.min(need, 60) || roomR >= roomL;
  const width = Math.max(0, Math.min(Math.max(need, 140), right ? roomR : roomL));
  const word = Math.max(...text.split(/\s+/).map((w) => textWidth(w, 6)));
  if (width < word * 1.04 + 3) return;
  const size = fitText(text, g.fs, width, g.rowH);
  const inkW = Math.min(width, textWidth(text, size) * 1.04 + 4);
  const x0 = right ? after : before - inkW;
  const cy = g.y + g.rowH / 2;
  g.inks?.push({ left: x0, right: x0 + inkW, top: cy - size * 0.6, bottom: cy + size * 0.6 });
  addLabel(
    slide,
    text,
    { left: right ? after : before - width, top: g.y, width, height: g.rowH },
    { size, color: INK, align: right ? "Left" : "Right" },
  );
}

/** Draws a row's milestone, bar, summary, process arrow or bracket and returns its left and right ends. */
function drawItem(
  slide: Slide,
  r: GanttRow,
  g: RowGeom,
  x1: number,
  x2: number,
  cy: number,
): [number, number] {
  const solid = (
    shape: string,
    box: { left: number; top: number; width: number; height: number },
    color: string,
  ) => {
    const sh = slide.shapes.addGeometricShape(shape as "Rectangle", box);
    sh.fill.setSolidColor(color);
    sh.lineFormat.visible = false;
    return sh;
  };
  if (r.kind === "milestone") {
    const d = Math.min(g.fs, g.rowH * 0.5);
    solid("Triangle", { left: x1 - d / 2, top: cy - d / 2, width: d, height: d }, r.color ?? INK);
    return [x1 - d / 2 + 1, x1 + d / 2 - 1];
  }
  const bw = Math.max(r.kind === "bar" ? 3 : 6, x2 - x1);
  if (r.kind === "bracket") {
    const th = Math.max(3, Math.min(6, g.rowH * 0.25));
    drawBracket(slide, { left: x1, top: cy - th / 2, width: bw, height: th }, r.color ?? INK);
  } else if (r.kind === "arrow") {
    const bh = Math.max(6, Math.min(g.fs * 1.4, g.rowH * 0.6));
    solid("HomePlate", { left: x1, top: cy - bh / 2, width: bw, height: bh }, r.color ?? g.accent);
  } else if (r.kind === "summary") {
    const color = r.color ?? g.summaryColor;
    solid("Rectangle", { left: x1, top: cy - 2, width: bw, height: 3 }, color);
    for (const tx of [x1, x1 + bw - 5])
      solid("Triangle", { left: tx, top: cy + 1, width: 5, height: 4 }, color).flip("Vertical");
  } else {
    const bh = Math.max(4, Math.min(g.fs, g.rowH * 0.36));
    solid("Rectangle", { left: x1, top: cy - bh / 2, width: bw, height: bh }, r.color ?? g.accent);
  }
  return [x1, x1 + bw];
}

/** A bracket: a rule over the span with ends turned down. */
function drawBracket(
  slide: Slide,
  b: { left: number; top: number; width: number; height: number },
  color: string,
): void {
  const parts = [
    { left: b.left, top: b.top, width: b.width, height: 1 },
    { left: b.left, top: b.top, width: 1, height: b.height },
    { left: b.left + b.width - 1, top: b.top, width: 1, height: b.height },
  ];
  for (const p of parts) {
    const r = slide.shapes.addGeometricShape("Rectangle", p);
    r.fill.setSolidColor(color);
    r.lineFormat.visible = false;
  }
}

/** The owner and Harvey ball columns of a row. */
function drawRowExtras(slide: Slide, r: GanttRow, g: RowGeom, cy: number): void {
  const { y, rowH } = g;
  if (g.showOwner && r.owner) {
    addLabel(
      slide,
      r.owner,
      { left: g.ownerX + 6, top: y, width: g.ownerColW - 8, height: rowH },
      { size: fitText(r.owner, g.fs, g.ownerColW - 8, rowH), color: INK, align: "Left" },
    );
  }
  if (g.showHarvey && r.progress !== undefined) {
    addHarveyBall(
      slide,
      g.harveyX + g.harveyColW / 2,
      cy,
      Math.min(g.fs + 1, rowH * 0.5),
      r.progress,
      {
        fillColor: g.accent,
        emptyColor: "#FFFFFF",
        borderColor: INK,
        borderWeight: 0.75,
      },
    );
  }
}

export const ganttComponent: PptxComponent<GanttState> = {
  type: "reducto.gantt",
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
      renderGantt(slide, state);
    }),
};
