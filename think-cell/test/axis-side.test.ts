import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  DEFAULT_STACKED_COLUMN,
  renderStackedColumn,
} from "../src/core/components/stacked-column.ts";

async function tickLefts(axisSide?: "start" | "end"): Promise<number[]> {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderStackedColumn(slide, { ...DEFAULT_STACKED_COLUMN, valueAxis: true, axisSide });
  return slide.shapes.items
    .filter((s) => /^€\d\.0tn$/.test(s.textFrame?.textRange?.text ?? ""))
    .map((s) => s.left);
}

test("tick labels on the opposite side sit right of the plot, as think-cell's axis wheel", async () => {
  const start = await tickLefts();
  const end = await tickLefts("end");
  assert.ok(start.length > 2 && end.length === start.length);
  assert.ok(Math.min(...end) > Math.max(...start) + 400);
});
