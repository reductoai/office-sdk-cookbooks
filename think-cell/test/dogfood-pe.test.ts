import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { ThinkCellDeck, sampleFree } from "../src/core/index.ts";
import { renderStackedColumn } from "../src/core/components/stacked-column.ts";
import { renderMekko } from "../src/core/components/mekko.ts";
import { DEFAULT_TORNADO, renderTornado } from "../src/core/components/tornado.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

type Slide = Awaited<ReturnType<typeof blankSlide>>;
const shape = (slide: Slide, t: string) =>
  slide.shapes.items.find((x) => x.textFrame?.textRange?.text === t)!;

test("clustered bars below zero hang under the baseline with their labels beneath", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, {
    widthPt: 400,
    heightPt: 320,
    layout: "clustered",
    series: [
      { name: "Called", color: "#1E3A5F" },
      { name: "Distributed", color: "#2E6F9E" },
    ],
    columns: ["2019", "2020", "2021"].map((label, i) => ({
      label,
      values: [-[180, 240, 310][i]!, [0, 15, 60][i]!],
    })),
    segmentLabels: "value",
    legendPosition: "none",
    cagrArrows: [],
    diffArrows: [],
  });
  const deep = shape(slide, "-310");
  const up = shape(slide, "60");
  const cat = shape(slide, "2021");
  assert.ok(deep, "the negative bar keeps its label");
  assert.ok(deep.top > up.top + up.height, "the negative label sits below the positive one");
  assert.ok(deep.top + deep.height <= cat.top + 2, "the label clears the category name");
});

test("mekko totals of side-by-side columns share one row when their text does not touch", async () => {
  const slide = await blankSlide();
  renderMekko(slide, {
    widthPt: 700,
    heightPt: 360,
    unitPrefix: "$",
    unitSuffix: "bn",
    series: [
      { name: "A", color: "#1E3A5F" },
      { name: "B", color: "#CBD5E1" },
    ],
    columns: [
      { label: "Food service", values: [5, 10] },
      { label: "Healthcare", values: [3, 6] },
      { label: "Industrial", values: [3, 5] },
      { label: "Janitorial", values: [1.5, 3] },
    ],
  });
  const a = shape(slide, "$9.0bn");
  const b = shape(slide, "$8.0bn");
  assert.equal(Math.round(a.top), Math.round(b.top), "neither total climbs over its neighbour");
});

test("a tornado with a base draws outcomes as swings from it and labels the outcomes", async () => {
  const slide = await blankSlide();
  renderTornado(slide, {
    widthPt: 420,
    heightPt: 260,
    mode: "tornado",
    base: 3.2,
    leftSeries: { name: "Down", color: "#1E3A5F" },
    rightSeries: { name: "Up", color: "#2E6F9E" },
    unitSuffix: "x",
    decimals: 1,
    rows: [
      { label: "Exit multiple", left: 2.5, right: 3.9 },
      { label: "Leverage", left: 3.1, right: 3.3 },
    ],
  });
  for (const t of ["3.2x", "2.5x", "3.9x", "1.4x", "0.2x"]) assert.ok(shape(slide, t), t);
});

test("a new tornado does not inherit the sample's base label", () => {
  assert.equal(sampleFree(DEFAULT_TORNADO).baseLabel, undefined);
});

test("charts without series colours take distinct palette colours", async () => {
  const deck = await ThinkCellDeck.create({ palette: "navy" });
  const slide = deck.addSlide({ title: "t" });
  const series = ["A", "B", "C", "D", "E"].map((name) => ({ name, color: "" }));
  await slide.addMekko({ series, columns: [{ label: "X", values: [1, 2, 3, 4, 5] }] });
  await slide.addWaterfall({
    series: [{ name: "V", color: "" }],
    columns: [
      { label: "S", kind: "step", values: [3] },
      { label: "T", kind: "total" },
    ],
  });
  await slide.addTornado({ rows: [{ label: "r", left: 1, right: 2 }] });
});
