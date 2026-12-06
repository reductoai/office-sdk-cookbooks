import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  DEFAULT_AREA_100_CHART,
  renderStackedColumn,
} from "../src/core/components/column/index.ts";

test("series names right of a narrow chart share one size and stack inside the frame", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  const state = {
    ...DEFAULT_AREA_100_CHART,
    widthPt: 172,
    heightPt: 285,
    valueAxis: false,
    legendPosition: "series" as const,
    series: DEFAULT_AREA_100_CHART.series.map((s, i) => ({
      ...s,
      name: i % 2 ? s.name : `${s.name} and partners worldwide`,
    })),
  };
  renderStackedColumn(slide, state);
  const names = new Set(state.series.map((s) => s.name));
  const text = (s: (typeof slide.shapes.items)[number]) => (s.textFrame?.textRange.text ?? "").replace(/\s+/g, " ");
  const boxes = slide.shapes.items.filter((s) => names.has(text(s)));
  assert.equal(boxes.length, names.size);
  const sizes = new Set(boxes.map((b) => b.textFrame!.textRange.font.size));
  assert.equal(sizes.size, 1);
  assert.ok(Math.min(...boxes.map((b) => b.top)) >= -1);
});
