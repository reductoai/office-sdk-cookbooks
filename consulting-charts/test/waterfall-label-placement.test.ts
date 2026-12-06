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

// "waterfall-label-placement": the step's 3 dragged above its column.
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

test("a segment label placed above its column sits above the column's top, on a leader into the column", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, {
    ...STATE,
    labels: [{ series: "Sales", category: "B", placement: "above" }],
  });
  const moved = label(slide, "3");
  const four = label(slide, "4");
  assert.ok(moved.top + moved.height <= four.top, "above the column it labels");
  const leader = slide.shapes.items.find((s: any) => s.name === "cc-leader");
  assert.ok(leader, "a leader");
  assert.equal(leader.width, 0);
  assert.ok(Math.abs(leader.top - (moved.top + moved.height)) < 0.5, "leader starts at the label");
});
