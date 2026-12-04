import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  DEFAULT_STACKED_COLUMN,
  renderStackedColumn,
  type StackedColumnState,
} from "../src/core/components/stacked-column.ts";

test("a Series CAGR arrow labels each stacked series' own growth right of the last column", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  const state: StackedColumnState = {
    ...DEFAULT_STACKED_COLUMN,
    series: [
      { name: "A", color: "#333333" },
      { name: "B", color: "#999999" },
    ],
    columns: [
      { label: "2020", values: [100, 50] },
      { label: "2021", values: [110, 60] },
      { label: "2022", values: [121, 72] },
    ],
    cagrArrows: [{ from: "2020", to: "2022", seriesLabels: true }],
    diffArrows: [],
  };
  renderStackedColumn(slide, state);
  const texts = slide.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");
  assert.ok(texts.includes("+10%"), "A grows 10% a year");
  assert.ok(texts.includes("+20%"), "B grows 20% a year");
  assert.ok(
    texts.some((t) => t.startsWith("+13%")),
    "the arrow keeps the total CAGR",
  );
});
