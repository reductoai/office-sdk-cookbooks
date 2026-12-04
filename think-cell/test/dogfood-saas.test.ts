import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { renderStackedColumn } from "../src/core/components/stacked-column.ts";
import { textWidth } from "../src/core/components/shared.ts";
import { DEFAULT_WATERFALL, renderWaterfall } from "../src/core/components/waterfall.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

const shape = (slide: Awaited<ReturnType<typeof blankSlide>>, t: string) =>
  slide.shapes.items.find((x) => x.textFrame?.textRange?.text === t)!;

const quarters = ["Q1 23", "Q2 23", "Q3 23", "Q4 23", "Q1 24", "Q2 24", "Q3 24", "Q4 24"];

test("category names that would touch their neighbours wrap inside a box that keeps a gap", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, {
    widthPt: 330,
    heightPt: 300,
    series: [{ name: "ARR", color: "#1E3A5F" }],
    columns: quarters.map((label, i) => ({ label, values: [10 + i] })),
    cagrArrows: [],
    diffArrows: [],
  });
  const a = shape(slide, "Q1 23");
  const b = shape(slide, "Q2 23");
  assert.ok(b.left - (a.left + a.width) >= 4, "a gap between neighbouring boxes");
  assert.ok(a.width - 2 < textWidth("Q1 23", 14), "the name wraps to two lines");
});

test("a stack without a value axis ends at its deepest negative, not at a tick below it", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, {
    widthPt: 400,
    heightPt: 300,
    series: [
      { name: "New", color: "#1E3A5F" },
      { name: "Churn", color: "#9CA3AF" },
    ],
    columns: quarters.map((label, i) => ({ label, values: [2.4 + i * 0.4, -(0.6 + i * 0.05)] })),
    segmentLabels: "value",
    legendPosition: "none",
    decimals: 2,
    cagrArrows: [],
    diffArrows: [],
  });
  const low = shape(slide, "-0.95");
  const cat = shape(slide, "Q4 24");
  assert.ok(cat.top - (low.top + low.height) < 20, "the names sit just under the deepest stack");
});

test("every waterfall label takes the decimals of the most precise value", async () => {
  const slide = await blankSlide();
  renderWaterfall(slide, {
    ...DEFAULT_WATERFALL,
    columns: [
      { label: "Subscription", kind: "step", values: [41.6, 0] },
      { label: "Services", kind: "step", values: [3.4, 0] },
      { label: "Revenue", kind: "total" },
    ],
    arrows: [],
  });
  assert.ok(shape(slide, "45.0"), "the computed total keeps one decimal");
});
