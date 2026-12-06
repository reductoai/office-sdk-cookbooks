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

type Slide = Awaited<ReturnType<typeof blankSlide>>;
const at = (slide: Slide, t: string) =>
  slide.shapes.items.find((x) => x.textFrame?.textRange?.text === t)!;

const base = { widthPt: 320, heightPt: 273, fontSize: 14, cagrArrows: [], diffArrows: [] };

test("a columns-and-lines chart lists its series right of the plot, the stack as drawn", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, {
    ...base,
    decimals: 0,
    series: [
      { name: "Line", color: "#0E2841", type: "line", axis: "secondary" },
      { name: "Top", color: "#156082" },
      { name: "Bottom", color: "#E97132" },
    ],
    columns: [
      { label: "2024", values: [3.5, 5.1, 14.9] },
      { label: "2025", values: [5.3, 3.9, 21.8] },
      { label: "2026", values: [4.1, 7.2, 35.1] },
    ],
  } as never);
  const ys = ["Top", "Bottom", "Line"].map((t) => at(slide, t).top);
  assert.ok(ys[0]! < ys[1]! && ys[1]! < ys[2]!, ys.join());
  // Both value axes show: the bars' on the left, the line's on the right, the legend past it.
  assert.ok(at(slide, "40") && at(slide, "4"));
  assert.ok(at(slide, "Line").left > at(slide, "4").left + 10);
});

test("a cluster's legend sits right of the plot, level with its top", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, {
    ...base,
    layout: "clustered",
    series: [
      { name: "A", color: "#156082" },
      { name: "B", color: "#E97132" },
    ],
    columns: [
      { label: "2024", values: [4, 2] },
      { label: "2026", values: [7, 5] },
    ],
  } as never);
  assert.ok(at(slide, "A").left > at(slide, "2026").left + 30);
  assert.ok(at(slide, "B").top > at(slide, "A").top);
});
