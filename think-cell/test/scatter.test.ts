import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { DEFAULT_SCATTER, renderBubble } from "../src/core/components/bubble.ts";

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

test("bubble gridlines rule the plot at inner ticks, as think-cell's axis wheel", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const count = (gridlines?: "horizontal" | "both") => {
    const slide = deck.slides.add({ layoutId: blank.id });
    renderBubble(slide, { ...DEFAULT_SCATTER, gridlines });
    return slide.shapes.items.filter((s) => s.type === "Line" && s.lineFormat.weight === 0.5)
      .length;
  };
  const none = count();
  const h = count("horizontal");
  assert.ok(h > none);
  assert.ok(count("both") > h);
});
