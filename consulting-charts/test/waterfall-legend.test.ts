import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { renderWaterfall, type WaterfallState } from "../src/core/components/waterfall.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

const label = (slide: any, text: string) =>
  slide.shapes.items.find((x: any) => x.textFrame?.textRange?.text === text);

// "waterfall-labels": build-up 4, 3 and a total in the series colour.
const STATE: WaterfallState = {
  widthPt: 400,
  heightPt: 300,
  series: [{ name: "Sales", color: "#156082" }],
  totalColor: "#156082",
  columns: [
    { label: "A", kind: "step", values: [4] },
    { label: "B", kind: "step", values: [3] },
    { label: "C", kind: "total" },
  ],
  arrows: [],
};

test("a waterfall legend sits right of the plot and skips totals drawn in a series colour", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, { ...STATE, showLegend: true });
  const name = label(slide, "Sales");
  assert.ok(name.left > label(slide, "C").left, "legend right of the last column");
  assert.ok(name.top < label(slide, "4").top, "legend level with the plot top");
  assert.equal(label(slide, "Subtotal / Total"), undefined);
});

test("a series label sits left of the first column, centred on its segment", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, { ...STATE, seriesLabels: true });
  const name = label(slide, "Sales");
  const cat = label(slide, "A");
  assert.ok(name.left + name.width < cat.left + cat.width / 2, "left of the first column");
  assert.ok(name.top > label(slide, "4").top, "below the column's top label");
});

test("a value line ends at the plot edge with a pointer and its rounded value beyond it", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, { ...STATE, valueLine: { value: 6.5 } });
  const values = slide.shapes.items.filter((x: any) => x.textFrame?.textRange?.text === "7");
  const pointer = slide.shapes.items.find((x: any) => x.geometricShapeType === "LeftArrow");
  assert.ok(pointer, "a pointer");
  const tip = values.find((v: any) => v.left > pointer.left);
  assert.ok(tip, "the value right of the pointer");
  assert.ok(Math.abs(tip.top + tip.height / 2 - (pointer.top + pointer.height / 2)) < 0.5);
});
