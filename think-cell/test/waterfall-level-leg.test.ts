import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { DEFAULT_WATERFALL, renderWaterfall } from "../src/core/components/waterfall.ts";

test("a total label under a level arrow's leg lifts above the leg", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderWaterfall(slide, {
    ...DEFAULT_WATERFALL,
    series: DEFAULT_WATERFALL.series.slice(0, 1),
    columns: [
      { label: "A", kind: "step", values: [100] },
      { label: "Rev", kind: "total" },
      { label: "Cost", kind: "step", values: [-6] },
      { label: "GM", kind: "total" },
      { label: "X", kind: "step", values: [-3] },
      { label: "EBIT", kind: "total" },
    ],
    arrows: [{ from: "Rev", to: "EBIT", mode: "delta" }],
  });
  const shapes = slide.shapes.items;
  const label = (t: string) => shapes.find((s) => s.textFrame?.textRange.text === t)!;
  const rev = label("100");
  const gm = label("94");
  // Rev's label sits on its column; the leg runs along Rev's top, under Rev's label bottom.
  const legY = rev.top + rev.height + 2;
  assert.ok(gm.top + gm.height <= legY + 1, `${gm.top + gm.height} > ${legY}`);
});
