import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { DEFAULT_LINE_CHART, renderStackedColumn } from "../src/core/components/stacked-column.ts";

test("gridlines rule the plot at each value tick but the baseline, behind the chart", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderStackedColumn(slide, { ...DEFAULT_LINE_CHART, gridlines: true });
  const shapes = slide.shapes.items;
  const grid = shapes.filter((s) => s.type === "Line" && s.lineFormat.color === "#D9D9D9");
  assert.ok(grid.length >= 2);
  const chartAt = shapes.findIndex((s) => s.type === "Chart");
  assert.ok(shapes.indexOf(grid.at(-1)!) < chartAt);
});

test("a value axis title sits above the plot, left of its labels' column", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderStackedColumn(slide, { ...DEFAULT_LINE_CHART, axisTitle: "€/MWh" });
  const title = slide.shapes.items.find((s) => s.textFrame?.textRange.text === "€/MWh");
  assert.ok(title);
  const chart = slide.shapes.items.find((s) => s.type === "Chart")!;
  assert.ok(title.top + title.height <= chart.top + 4);
});
