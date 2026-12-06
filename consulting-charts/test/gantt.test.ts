import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { validateChartSpec } from "../src/core/validate.ts";
import { calendar, isoWeek, timeAxis, usWeek } from "../src/core/chart/scale.ts";
import { fmtDay } from "../src/core/chart/intl.ts";
import { insertChart } from "../src/core/insert.ts";
import {
  DEFAULT_GANTT,
  type GanttRow,
  type GanttState,
  renderGantt,
  resolveAnchors,
} from "../src/core/components/gantt.ts";

test("date captions give the day and the month's name in the locale's order, the year on request", () => {
  assert.equal(fmtDay(Date.UTC(2026, 2, 1), "en-US"), "Mar 1");
  assert.equal(fmtDay(Date.UTC(2026, 2, 1), "en-GB"), "1 Mar");
  assert.equal(fmtDay(Date.UTC(2027, 0, 5), "en-GB", true), "5 Jan 2027");
  assert.equal(fmtDay(Date.UTC(2027, 0, 5), "en-US", true), "Jan 5, 2027");
  assert.match(fmtDay(Date.UTC(2026, 2, 1), "de-DE"), /^1\. M\S+$/);
  // The last millisecond of a UTC day is still that day, whatever the machine's zone.
  assert.equal(fmtDay(Date.UTC(2026, 2, 1, 23, 59), "en-GB"), "1 Mar");
});

test("calendar month names are the locale's", () => {
  const lo = Date.UTC(2026, 2, 1);
  const hi = Date.UTC(2026, 5, 1);
  assert.deepEqual(calendar("month", lo, hi, { locale: "en-US" }).map((c) => c.names.at(-1)), ["Mar", "Apr", "May"]);
  assert.deepEqual(calendar("month", lo, hi, { locale: "fr-FR" }).map((c) => c.names.at(-1)), ["mars", "avr.", "mai"]);
  assert.equal(calendar("month", lo, hi, { locale: "en-GB", withYear: true })[0]!.names[0], "Mar 2026");
});

const textsOf = (state: GanttState) => {
  return PowerPointPresentation.create().then((deck) => {
    const slide = deck.slides.add();
    renderGantt(slide, state);
    return slide.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");
  });
};

test("every date caption of a Gantt follows its locale", async () => {
  const rows: GanttRow[] = [
    { ...task("Plan", "2026-01-05", "2026-02-27"), kind: "arrow", dates: true },
    task("Go", "2026-05-04"),
  ];
  const base = { ...DEFAULT_GANTT, shading: [], rows, today: "2026-03-02", todayLabel: undefined, rangeStart: "2026-01-01", rangeEnd: "2026-06-30" };
  const lines = [{ date: "2026-04-01", label: true as const }];
  const gb = await textsOf({ ...base, dateLines: lines, locale: "en-GB" } as GanttState);
  for (const t of ["5 Jan - 27 Feb", "4 May", "2 Mar", "1 Apr"]) assert.ok(gb.includes(t), t);
  assert.ok(!gb.some((t) => /\d+\/\d+\/\d+/.test(t)), "no all-numeric date");
  const us = await textsOf({ ...base, dateLines: lines, locale: "en-US" } as GanttState);
  for (const t of ["Jan 5 - Feb 27", "May 4", "Mar 2", "Apr 1"]) assert.ok(us.includes(t), t);
  const de = await textsOf({ ...base, locale: "de-DE" } as GanttState);
  assert.ok(de.includes("4. Mai"));
  assert.ok(de.some((t) => t.startsWith("März")), "the calendar names months in German");
});

test("a Gantt whose timeline spans two years puts the year in its captions", async () => {
  const rows: GanttRow[] = [task("Go", "2027-01-05"), { ...task("Build", "2026-11-02", "2026-12-18"), dates: true }];
  const texts = await textsOf({ ...DEFAULT_GANTT, shading: [], rows, today: undefined, rangeStart: undefined, rangeEnd: undefined, locale: "en-GB" } as GanttState);
  assert.ok(texts.includes("5 Jan 2027"));
  assert.ok(texts.includes("2 Nov 2026 - 18 Dec 2026"));
});

test("insertChart takes a locale for the chart's dates; a spec's own wins; a bad tag fails the check", async () => {
  const deck = await PowerPointPresentation.create();
  const state = { ...DEFAULT_GANTT, shading: [], today: undefined, rows: [task("Go", "2026-05-04")] };
  const a = await insertChart(deck, { kind: "gantt", state }, { locale: "en-GB" });
  assert.equal((a.state as { locale?: string }).locale, "en-GB");
  const b = await insertChart(deck, { kind: "gantt", state: { ...state, locale: "de-DE" } }, { locale: "en-GB" });
  assert.equal((b.state as { locale?: string }).locale, "de-DE");
  const bad = validateChartSpec({ kind: "gantt", state: { ...state, locale: "english_UK" } });
  assert.ok(!bad.ok && bad.errors.some((e) => e.includes("BCP 47")));
});

test("weeks number by ISO 8601 from Monday and by US weeks from Sunday", () => {
  assert.equal(isoWeek(Date.UTC(2026, 10, 30)), 49);
  assert.equal(isoWeek(Date.UTC(2026, 11, 28)), 53);
  assert.equal(isoWeek(Date.UTC(2027, 0, 4)), 1);
  assert.equal(isoWeek(Date.UTC(2027, 0, 1)), 53);
  assert.equal(usWeek(Date.UTC(2027, 0, 1)), 1);
});
const task = (
  task: string,
  start: string,
  end?: string,
  anchor?: GanttRow["anchor"],
): GanttRow => ({
  workstream: "W",
  task,
  kind: end ? "bar" : "milestone",
  start,
  end,
  anchor,
});

test("an anchored end follows its target's end while the start stays", () => {
  const rows = resolveAnchors([
    task("Build", "2026-12-01", "2027-01-20"),
    task("Test", "2026-12-15", "2026-12-31", { end: "Build|end" }),
  ]);
  assert.equal(rows[1]!.start, "2026-12-15");
  assert.equal(rows[1]!.end, "2027-01-20");
});

test("anchors chain, a milestone moves whole, and a cycle keeps its own dates", () => {
  const rows = resolveAnchors([
    task("A", "2026-01-01", "2026-02-01"),
    task("B", "2026-01-10", "2026-03-01", { start: "A|end" }),
    task("Go", "2026-01-01", undefined, { start: "B|end" }),
    task("X", "2026-05-01", "2026-06-01", { end: "Y|start" }),
    task("Y", "2026-05-10", "2026-07-01", { start: "X|end" }),
  ]);
  assert.equal(rows[1]!.start, "2026-02-01");
  assert.equal(rows[2]!.start, "2026-03-01");
  assert.equal(rows[2]!.end, undefined);
  assert.ok(rows[3]!.end && rows[4]!.start);
});

const width = (t: string) => t.length * 6;

test("the time axis picks the finest unit whose names fit, under its parent unit", () => {
  const lo = Date.UTC(2026, 0, 1);
  const hi = Date.UTC(2028, 0, 1);
  const narrow = timeAxis(lo, hi, 200, width, 4);
  assert.deepEqual(narrow.tiers.map((t) => t.unit), ["year", "quarter"]);
  assert.deepEqual(narrow.tiers[0]!.cells.map((c) => c.names[0]), ["2026", "2027"]);
  const wide = timeAxis(lo, hi, 1000, width, 4);
  assert.deepEqual(wide.tiers.map((t) => t.unit), ["quarter", "month"]);
  assert.equal(wide.tiers[1]!.cells.length, 24);
  assert.ok(wide.tiers[0]!.cells[0]!.names[0]!.includes("2026"), "the top tier carries the year");
  assert.deepEqual(wide.domain.ticks, wide.tiers[1]!.cells.map((c) => c.start));
});

test("calendar cells tile the range exactly, cut at its ends", () => {
  const lo = Date.UTC(2026, 11, 20);
  const hi = Date.UTC(2027, 1, 10);
  for (const unit of ["year", "quarter", "month", "week", "day"] as const) {
    const cells = calendar(unit, lo, hi);
    assert.equal(cells[0]!.start, lo);
    assert.equal(cells.at(-1)!.end, hi);
    cells.slice(1).forEach((x, i) => assert.equal(x.start, cells[i]!.end));
  }
  assert.equal(timeAxis(lo, hi, 400, width, 4, { units: ["month", "week"] }).tiers[1]!.unit, "week");
});

test("process arrows, brackets and date-range captions", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  const rows: GanttRow[] = [
    { ...task("Plan", "2026-01-05", "2026-02-27"), kind: "arrow", dates: true },
    { ...task("Window", "2026-03-02", "2026-04-30"), kind: "bracket" },
    { ...task("Go", "2026-05-04"), dates: false, barLabel: "Launch" },
  ];
  renderGantt(slide, { ...DEFAULT_GANTT, shading: [], rows, locale: "en-US" } as GanttState);
  const texts = slide.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");
  assert.ok(texts.includes("Jan 5 - Feb 27"));
  assert.ok(texts.includes("Launch"));
  assert.ok(!texts.includes("May 4"), "a milestone's date hides on request");
  assert.equal(slide.shapes.items.filter((s) => s.geometricShapeType === "HomePlate").length, 1);
});

test("anchors name rows by index when tasks share a name, and pin extra items too", () => {
  const bar = (start: string, end: string): GanttRow => ({
    workstream: "",
    task: "Label",
    kind: "bar",
    start,
    end,
  });
  const rows = resolveAnchors([
    {
      ...bar("2026-12-22", "2026-12-28"),
      items: [{ kind: "milestone", start: "2027-01-01", anchor: { start: "row:1:0|end" } }],
    },
    { ...bar("2026-12-15", "2026-12-31"), anchor: { end: "row:0:0|end" } },
  ]);
  assert.equal(rows[1]!.end, "2026-12-28");
  assert.equal(rows[0]!.items![0]!.start, "2026-12-28");
});

test("the spec check rejects an anchor that names no item or a shared task name", () => {
  const bar = (start: string, end: string): GanttRow => ({
    workstream: "",
    task: "Label",
    kind: "bar",
    start,
    end,
  });
  const res = validateChartSpec({
    kind: "gantt",
    state: {
      rows: [
        bar("2026-12-22", "2026-12-28"),
        {
          ...bar("2026-12-15", "2026-12-31"),
          anchor: { end: "Label|end", start: "row:5:0|start" },
        },
      ],
    },
  });
  assert.equal(res.ok, false);
  assert.equal(
    (res as { errors: string[] }).errors.filter((e) => e.includes("names no item")).length,
    2,
  );
});

test("a gantt row may drop its activity label", () => {
  const row = (task: unknown) => ({
    workstream: "",
    task,
    kind: "bar",
    start: "2026-12-01",
    end: "2026-12-05",
  });
  const ok = validateChartSpec({ kind: "gantt", state: { rows: [row("")] } } as never);
  assert.equal(ok.ok, true);
  const bad = validateChartSpec({ kind: "gantt", state: { rows: [row(undefined)] } } as never);
  assert.equal(bad.ok, false);
});
