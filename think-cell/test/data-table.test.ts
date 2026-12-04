import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  DEFAULT_STACKED_COLUMN,
  renderStackedColumn,
  type StackedColumnState,
} from "../src/core/components/stacked-column.ts";

test("a table series leaves the stack for a data table row under the category names", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  const state: StackedColumnState = {
    ...DEFAULT_STACKED_COLUMN,
    series: [
      DEFAULT_STACKED_COLUMN.series[0]!,
      { name: "Growth", color: "#000", type: "table", unit: { suffix: "%", decimals: 1 } },
    ],
    columns: [
      { label: "2023", values: [10, null] },
      { label: "2024", values: [12, 20] },
    ],
    cagrArrows: [],
    diffArrows: [],
  };
  renderStackedColumn(slide, state);
  const boxes = slide.shapes.items.flatMap((s) => {
    const text = s.textFrame?.textRange?.text;
    return text ? [{ text, top: s.top, left: s.left, width: s.width }] : [];
  });
  const at = (t: string) => boxes.find((b) => b.text === t)!;
  assert.ok(at("20.0%"), "the row shows its value in its own number format");
  assert.ok(at("Growth").left + at("Growth").width <= at("2023").left, "row name left of the plot");
  assert.ok(at("20.0%").top > at("2024").top, "the row sits under the category names");
  assert.ok(!boxes.some((b) => b.text.includes("32")), "the stack total ignores the table row");
});
