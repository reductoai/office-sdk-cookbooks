import assert from "node:assert/strict";
import { test } from "node:test";
import type { Mark } from "../src/core/chart/scene.ts";
import { DEFAULT_GANTT, ganttScene, type GanttRow, type GanttState } from "../src/core/components/gantt.ts";

const bar = (task: string, start: string, end?: string, extra: Partial<GanttRow> = {}): GanttRow => ({
  workstream: "",
  task,
  kind: end ? "bar" : "milestone",
  start,
  end,
  ...extra,
});

const STATE: GanttState = {
  ...DEFAULT_GANTT,
  widthPt: 800,
  heightPt: 337,
  rangeStart: "2026-12-06",
  rangeEnd: "2027-02-13",
  locale: "en-US",
  today: "2026-12-15",
  showOwner: false,
  showHarveyBalls: false,
  shading: [],
  rows: [
    bar("Prep", "2026-12-29", "2027-01-04", { style: "dashed" }),
    bar("Build", "2026-12-15", "2027-01-04", { separator: true }),
    bar("Go", "2027-01-20"),
  ],
};

type Rect = Extract<Mark, { kind: "rect" }>;
type Text = Extract<Mark, { kind: "text" }>;
const rects = (s: GanttState) => ganttScene(s).marks.filter((m): m is Rect => m.kind === "rect");
const texts = (s: GanttState) => ganttScene(s).marks.filter((m): m is Text => m.kind === "text");
const text = (s: GanttState, t: string) => texts(s).find((m) => m.lines.join(" ") === t);
const byKey = (s: GanttState, key: string, role = "bar") => rects(s).find((m) => m.key === key && m.role === role)!;
const near = (a: number, b: number, msg: string) => assert.ok(Math.abs(a - b) < 0.01, `${msg}: ${a} vs ${b}`);

test("a bar covers its end day, and a dashed bar is outlined with a dash", () => {
  const dashed = byKey(STATE, "row:0:0");
  const solid = byKey(STATE, "row:1:0");
  assert.equal(dashed.stroke?.dash, "dash");
  assert.equal(solid.stroke?.dash, undefined);
  // Dec 15 - Jan 4 is 21 days, Dec 29 - Jan 4 is 7 days, both inclusive.
  // The dashed outline sits inside the item's days, half its weight in from each side.
  const w = dashed.stroke!.weight;
  near(solid.rect.width / (dashed.rect.width + w), 3, "21 days to 7");
  near(solid.rect.left + solid.rect.width, dashed.rect.left + dashed.rect.width + w / 2, "same end day");
});

test("rows stack down the body in order, each label level with its bar", () => {
  const t = ["Prep", "Build", "Go"].map((n) => text(STATE, n)!);
  t.slice(1).forEach((m, i) => assert.ok(m.box.top > t[i]!.box.top));
  const solid = byKey(STATE, "row:1:0");
  const mid = (r: { top: number; height: number }) => r.top + r.height / 2;
  assert.ok(Math.abs(mid(t[1]!.box) - mid(solid.rect)) < t[1]!.box.height / 2);
});

test("the calendar names whole units across the range, coarse over fine", () => {
  const cal = texts(STATE).filter((m) => m.role === "calendar");
  const tiers = [...new Set(cal.map((m) => m.box.top))].sort((a, b) => a - b);
  assert.equal(tiers.length, 2);
  const top = cal.filter((m) => m.box.top === tiers[0]).map((m) => m.lines[0]);
  assert.ok(top.some((n) => n!.includes("Jan")), "months over weeks or days: " + top.join());
});

test("a separator rules under its row, and the today line is long dashes", () => {
  const lines = ganttScene(STATE).marks.filter((m) => m.kind === "line");
  assert.ok(lines.some((m) => m.role === "separator"));
  assert.ok(lines.some((m) => m.role === "date-line" && m.stroke.dash === "longDash"));
});

test("an unlabelled date line has no caption; a labelled one adds a pointer and its caption", () => {
  const s = { ...STATE, dateLines: [{ date: "2027-01-25" }, { date: "2027-02-10", label: true }] };
  assert.equal(text(s, "Jan 25, 2027"), undefined);
  assert.ok(text(s, "Feb 10, 2027"));
  assert.equal(rects(s).filter((m) => m.role === "pointer").length, 2, "today and the labelled line");
});

test("an item's dates are captioned in its own row", () => {
  const s = { ...STATE, rows: [bar("Plan", "2026-12-15", "2027-01-04", { dates: true }), ...STATE.rows] };
  const t = text(s, "Dec 15, 2026 - Jan 4, 2027")!;
  const b = byKey(s, "row:0:0");
  const next = text(s, "Prep")!;
  assert.ok(t.box.top >= b.rect.top - t.box.height && t.box.top < next.box.top, "inside the first row");
});

test("a bar overlapping an earlier one on its row drops half a bar and is drawn behind it", () => {
  const s = { ...STATE, rows: [bar("Two", "2026-12-15", "2027-01-04", { items: [{ kind: "bar", start: "2027-01-01", end: "2027-01-15" }] })] };
  const ms = rects(s).filter((m) => m.role === "bar");
  const first = ms.findIndex((m) => m.key === "row:0:0");
  const second = ms.findIndex((m) => m.key === "row:0:1");
  assert.ok(second < first, "drawn first, so behind");
  near(ms[second]!.rect.top - ms[first]!.rect.top, ms[first]!.rect.height / 2, "half a bar down");
});

test("a bar past the range runs on as an arrow past the body", () => {
  const s = { ...STATE, rows: [bar("Long", "2027-01-20", "2027-03-30", { dates: true })] };
  const arrow = rects(s).find((m) => m.preset === "RightArrow")!;
  const grid = ganttScene(s).marks.filter((m) => m.kind === "line" && m.role === "header-rule")[0]!;
  assert.ok(arrow && grid.kind === "line");
  assert.ok(text(s, "Jan 20, 2027 - Mar 30, 2027"));
});

test("a shade bracket hangs under the body with its dates, or over it when dragged to the top", () => {
  for (const bracket of [true, "top"] as const) {
    const s = { ...STATE, shading: [{ start: "2027-01-10", end: "2027-01-20", bracket }] };
    const br = rects(s).find((m) => m.preset === "RightBracket")!;
    const dates = text(s, "Jan 10, 2027 - Jan 20, 2027")!;
    const first = text(s, "Prep")!;
    if (bracket === "top") assert.ok(br.rect.top + br.rect.height / 2 < first.box.top && dates.box.top < br.rect.top + br.rect.height);
    else assert.ok(br.rect.top > first.box.top && dates.box.top > br.rect.top);
  }
});
