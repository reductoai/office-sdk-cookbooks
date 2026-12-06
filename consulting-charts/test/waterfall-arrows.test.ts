import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { DEFAULT_WATERFALL, renderWaterfall, waterfallScene, type WaterfallState } from "../src/core/components/waterfall.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

const texts = (slide: any) =>
  slide.shapes.items.map((x: any) => x.textFrame?.textRange?.text).filter(Boolean);
const label = (slide: any, text: string) =>
  slide.shapes.items.find((x: any) => x.textFrame?.textRange?.text === text);

// "waterfall-comparison-arrows": build-up 4, 3 and a total.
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

test("a level arrow can run from a column's top to its bottom", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, {
    ...STATE,
    arrows: [{ from: "C", to: "C", toEnd: "bottom", mode: "percent" }],
  });
  assert.ok(texts(slide).includes("-100%"));
});

test("a level arrow reattached to a step's bottom measures that level", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, {
    ...STATE,
    arrows: [{ from: "C", to: "B", toEnd: "bottom", mode: "percent" }],
  });
  assert.ok(texts(slide).includes("-43%"));
});

test("a CAGR arrow reads step values and slopes over the columns between", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, { ...STATE, cagrArrows: [{ from: "A", to: "C" }] });
  const pill = label(slide, "+32% per period");
  assert.ok(pill, "(7/4)^(1/2) - 1");
  assert.ok(pill.top + pill.height < label(slide, "3").top, "clear of the middle column");
  const adjacent: any = await blankSlide();
  renderWaterfall(adjacent, { ...STATE, cagrArrows: [{ from: "B", to: "C" }] });
  assert.ok(label(adjacent, "+133% per period"), "7/3 - 1 over one period");
});

test("a reversed column runs against its sign and keeps its label", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, {
    ...STATE,
    columns: [
      { label: "A", kind: "step", values: [4], reversed: true },
      { label: "B", kind: "step", values: [3] },
      { label: "C", kind: "total" },
    ],
  });
  assert.ok(texts(slide).includes("4"));
  assert.ok(texts(slide).includes("-1"));
});

test("a falling step shows its signed change and a negative total labels its top", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, {
    ...STATE,
    columns: [
      { label: "A", kind: "step", values: [4] },
      { label: "B", kind: "step", values: [-6] },
      { label: "C", kind: "total" },
    ],
  });
  assert.ok(texts(slide).includes("-6"));
  assert.ok(!texts(slide).includes("6"));
  const total = label(slide, "-2");
  const six = label(slide, "-6");
  const mid = (six.top + six.height / 2 + label(slide, "C").top) / 2;
  assert.ok(total.top + total.height < mid, "the total's label sits on the baseline, not below");
});

test("a column break rules both cut edges past the bar and keeps a short segment's label centred", async () => {
  const slide: any = await blankSlide();
  renderWaterfall(slide, { ...STATE, valueBreak: { from: 4, to: 6.99 } });
  const edges = slide.shapes.items.filter(
    (x: any) => x.type === "Line" && x.lineFormat.weight === 0.75 && x.height > 1,
  );
  assert.equal(edges.length, 4, "two edges on each of the two broken columns");
  const three = label(slide, "3");
  assert.ok(three, "the squashed step keeps its label");
});

test("an arrow between any two columns of the default waterfall keeps its label at the usual sizes", () => {
  const names = DEFAULT_WATERFALL.columns.map((c) => c.label);
  for (const fontSize of [8, 14, 20])
    for (const from of names)
      for (const to of names) {
        if (from === to) continue;
        const scene = waterfallScene({ ...DEFAULT_WATERFALL, fontSize, arrows: [{ from, to, mode: "percent" }] });
        const lost = scene.dropped.filter((d) => d.text.endsWith("%"));
        assert.deepEqual(lost, [], `${fontSize}pt ${from} -> ${to}`);
      }
});
