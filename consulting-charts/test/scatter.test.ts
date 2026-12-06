import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { bubbleScene, DEFAULT_BUBBLE_MATRIX, DEFAULT_SCATTER, renderBubble } from "../src/core/components/bubble.ts";
import { validateChartSpec } from "../src/core/validate.ts";
import { loadWorkbook } from "../src/editor/datasheet.ts";
import { workbookToState } from "../src/sheet/datasheet.ts";

test("an unsized scatter survives a datasheet round trip with its Size cells empty", async () => {
  const { workbook, range } = await loadWorkbook("reducto.bubble", DEFAULT_SCATTER);
  const res = workbookToState("reducto.bubble", workbook, range, DEFAULT_SCATTER);
  assert.deepEqual(res.problems, []);
  assert.deepEqual((res.state as typeof DEFAULT_SCATTER).points, DEFAULT_SCATTER.points);
});

test("a scatter point needs no size; a bubble point still does, and the check says why", () => {
  assert.ok(DEFAULT_SCATTER.points.every((p) => p.size === undefined), "the scatter sample leaves size out");
  assert.ok(validateChartSpec({ kind: "bubble", state: DEFAULT_SCATTER }).ok);
  const sized = { ...DEFAULT_SCATTER, points: DEFAULT_SCATTER.points.map((p) => ({ ...p, size: 1 })) };
  assert.deepEqual(bubbleScene(DEFAULT_SCATTER), bubbleScene(sized), "unsized points draw as equal markers");
  const [first, ...rest] = DEFAULT_BUBBLE_MATRIX.points;
  const { size: _, ...unsized } = first!;
  const check = validateChartSpec({ kind: "bubble", state: { ...DEFAULT_BUBBLE_MATRIX, points: [unsized, ...rest] } });
  assert.ok(!check.ok);
  assert.ok(check.errors.some((e) => e.includes(`"${first!.label}" needs a size above 0`)), check.errors.join("; "));
});

test("a scatter chart draws native markers, a shape per group, and no size key", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderBubble(slide, DEFAULT_SCATTER);
  const chart = slide.shapes.items.find((s) => s.type === "Chart")!.getChart();
  assert.match(String(chart.chartType), /scatter/i);
  assert.deepEqual(
    chart.series.items.map((s) => s.markerStyle),
    ["Circle", "Square"],
  );
  const texts = slide.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");
  assert.ok(texts.includes("Northwind"));
  assert.ok(!texts.some((t) => t.startsWith("$")), "no bubble size key");
});

test("bubble gridlines rule the plot at inner ticks", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const count = (gridlines?: "horizontal" | "both") => {
    const slide = deck.slides.add({ layoutId: blank.id });
    renderBubble(slide, { ...DEFAULT_SCATTER, gridlines });
    return slide.shapes.items.filter((s) => s.type === "Line" && s.lineFormat.weight === 0.25)
      .length;
  };
  const none = count();
  const h = count("horizontal");
  assert.ok(h > none);
  assert.ok(count("both") > h);
});
