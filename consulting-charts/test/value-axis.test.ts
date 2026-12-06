import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { renderStackedColumn } from "../src/core/components/column/index.ts";
import { stepDecimals } from "../src/core/chart/index.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

const texts = (slide: Awaited<ReturnType<typeof blankSlide>>) =>
  slide.shapes.items.map((x) => x.textFrame?.textRange?.text).filter(Boolean);

const line = (name: string) => ({ name, color: "#2E6E9E", type: "line" as const });

test("a step's decimals: 0.5 needs one, 5 and 25 none", () => {
  assert.deepEqual([0.5, 5, 25, 0.25, 1].map(stepDecimals), [1, 0, 0, 2, 0]);
});

test("a line chart's axis runs from zero to the first tick over the data", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, {
    widthPt: 298,
    heightPt: 281,
    fontSize: 14,
    legendPosition: "series",
    cagrArrows: [],
    diffArrows: [],
    series: [line("A"), line("B")],
    columns: [
      { label: "2024", values: [4.1, 5.1] },
      { label: "2025", values: [5.3, 2.4] },
      { label: "2026", values: [3.2, 2] },
    ],
  } as never);
  const ticks = texts(slide).map(Number).filter((v) => Number.isFinite(v) && v < 2000);
  assert.equal(Math.min(...ticks), 0);
  assert.equal(ticks.filter((v) => v >= 5.3).length, 1, String(ticks));
});

test("a stacked area's axis ticks whole numbers from 0 up to 10 for a 9.2 stack", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, {
    widthPt: 270,
    heightPt: 257,
    fontSize: 14,
    area: true,
    valueAxis: true,
    legendPosition: "series",
    cagrArrows: [],
    diffArrows: [],
    series: [
      { name: "A", color: "#2E6E9E" },
      { name: "B", color: "#E07B39" },
    ],
    columns: [
      { label: "2024", values: [4.1, 5.1] },
      { label: "2025", values: [5.3, 2.4] },
      { label: "2026", values: [3.2, 2] },
    ],
  } as never);
  const t = texts(slide);
  for (const v of ["0", "10"]) assert.ok(t.includes(v), v + " in " + t.join("|"));
  assert.ok(!t.some((v) => /^\d+\.\d+$/.test(v!)), t.join("|"));
});
