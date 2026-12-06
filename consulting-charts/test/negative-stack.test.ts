import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  DEFAULT_STACKED_COLUMN,
  renderStackedColumn,
} from "../src/core/components/column/index.ts";

test("negative values stack below 0 with their labels", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderStackedColumn(slide, {
    ...DEFAULT_STACKED_COLUMN,
    unitPrefix: "",
    unitSuffix: "",
    series: [
      { name: "In", color: "#A61C1C" },
      { name: "Out", color: "#9CA3AF" },
    ],
    columns: [
      { label: "A", values: [40, -60] },
      { label: "B", values: [80, -20] },
    ],
    cagrArrows: [],
    diffArrows: [],
  });
  const mid = (t: string) => {
    const s = slide.shapes.items.find((x) => x.textFrame?.textRange?.text === t);
    return s ? s.top + s.height / 2 : NaN;
  };
  // Shares of each stack's whole height; the total is the net sum.
  assert.ok(mid("-60%") > mid("40%"));
  assert.ok(mid("-60%") > mid("-20%"));
  assert.ok(mid("80%") < mid("40%"));
  // A net-negative stack's total stands past its negative end.
  assert.ok(mid("-20.0") > mid("-60%"));
});
