import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { renderStackedColumn } from "../src/core/components/column/index.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

const state = (extra: object = {}) => ({
  widthPt: 300,
  heightPt: 273,
  fontSize: 14,
  layout: "100%",
  showTotals: true,
  cagrArrows: [],
  diffArrows: [],
  series: [
    { name: "A", color: "#156082" },
    { name: "B", color: "#E97132" },
  ],
  columns: [
    { label: "2024", values: [4.37, 18.63], hundred: 23 },
    { label: "2025", values: [5.85, 39.15], hundred: 45 },
  ],
  ...extra,
});

// "03 100 Percent Column": the 100%= cells print as typed, and "← 100%" marks the top.
test("a 100% chart prints its 100%= cells whole and marks 100% right of its last column", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, state() as never);
  const shapes = slide.shapes.items;
  const text = (t: string) => shapes.find((x) => x.textFrame?.textRange?.text === t);
  assert.ok(text("23") && text("45"));
  assert.ok(!text("23.00"));
  const marker = text("100%")!;
  assert.ok(marker.left > text("2025")!.left + 20);
  const lines = shapes.filter((x) => x.type === "Line");
  assert.ok(lines.some((x) => x.lineFormat.endArrowheadStyle === "Triangle" || x.lineFormat.beginArrowheadStyle === "Triangle"));
});

test("hundredMarker: false hides the marker", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, state({ hundredMarker: false }) as never);
  assert.ok(!slide.shapes.items.some((x) => x.textFrame?.textRange?.text === "100%"));
});
