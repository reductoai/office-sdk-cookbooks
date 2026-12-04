import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  DEFAULT_GANTT,
  type GanttRow,
  calendarTiers,
  fmtShortDate,
  isoWeek,
  renderGantt,
  resolveAnchors,
} from "../src/core/components/gantt.ts";

test("milestone dates read M/D/YY, as think-cell's 12/20/26", () => {
  assert.equal(fmtShortDate(Date.UTC(2026, 11, 20)), "12/20/26");
  assert.equal(fmtShortDate(Date.UTC(2027, 0, 5)), "1/5/27");
});

test("the week tier numbers weeks by ISO 8601, as think-cell's 49 to 53 then 01", () => {
  assert.equal(isoWeek(Date.UTC(2026, 10, 30)), 49);
  assert.equal(isoWeek(Date.UTC(2026, 11, 28)), 53);
  assert.equal(isoWeek(Date.UTC(2027, 0, 4)), 1);
  assert.equal(isoWeek(Date.UTC(2027, 0, 1)), 53);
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

test("an anchored end follows its target's end while the start stays, as think-cell's task anchor", () => {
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

test("a two-year span too narrow for month names steps up to years over quarters", () => {
  const months = Array.from({ length: 24 }, (_, i) => {
    const year = 2026 + Math.floor(i / 12);
    const month = i % 12;
    return { year, month, startMs: Date.UTC(year, month, 1), endMs: Date.UTC(year, month + 1, 1) };
  });
  const span = { start: months[0]!.startMs, end: months[23]!.endMs, months };
  const narrow = (ms: number) => ((ms - span.start) / (span.end - span.start)) * 200;
  const [years, quarters] = calendarTiers(span, narrow, 9);
  assert.deepEqual(
    years!.map((c) => c.label),
    ["2026", "2027"],
  );
  assert.equal(quarters!.length, 8);
  const wide = (ms: number) => narrow(ms) * 5;
  assert.equal(calendarTiers(span, wide, 9)[1]!.length, 24);
});

test("process arrows, brackets and date-range captions, as think-cell's Gantt items", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  const rows: GanttRow[] = [
    { ...task("Plan", "2026-01-05", "2026-02-27"), kind: "arrow", dates: true },
    { ...task("Window", "2026-03-02", "2026-04-30"), kind: "bracket" },
    { ...task("Go", "2026-05-04"), dates: false, barLabel: "Launch" },
  ];
  renderGantt(slide, { ...DEFAULT_GANTT, shading: [], rows });
  const texts = slide.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");
  assert.ok(texts.includes("1/5/26\u20132/27/26"));
  assert.ok(texts.includes("Launch"));
  assert.ok(!texts.includes("5/4/26"), "a milestone's date hides on request");
  assert.equal(slide.shapes.items.filter((s) => s.geometricShapeType === "HomePlate").length, 1);
});
