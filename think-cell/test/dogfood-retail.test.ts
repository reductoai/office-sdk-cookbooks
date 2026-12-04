import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { clusterLabelSpot, renderStackedColumn } from "../src/core/components/stacked-column.ts";
import { renderTable } from "../src/core/components/table.ts";
import { textWidth } from "../src/core/components/shared.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

type Slide = Awaited<ReturnType<typeof blankSlide>>;
const shapes = (slide: Slide, t: string) =>
  slide.shapes.items.filter((x) => x.textFrame?.textRange?.text === t);
const font = (slide: Slide, t: string) => shapes(slide, t)[0]!.textFrame!.textRange!.font;

const chart = (over: object) =>
  ({
    widthPt: 420,
    heightPt: 300,
    layout: "stacked",
    segmentLabels: "value",
    showTotals: true,
    legendPosition: "none",
    decimals: 0,
    cagrArrows: [],
    diffArrows: [],
    ...over,
  }) as never;

test("a lone bar series shows its value once, without a repeated total", async () => {
  const slide = await blankSlide();
  renderStackedColumn(
    slide,
    chart({
      orientation: "bar",
      unitSuffix: "%",
      series: [{ name: "Switched", color: "#1E3A5F" }],
      columns: [
        { label: "Gen Z", values: [38] },
        { label: "Boomers", values: [14] },
      ],
    }),
  );
  assert.equal(shapes(slide, "38%").length, 1);
});

test("a 100% chart of shares does not label every column 100%", async () => {
  const slide = await blankSlide();
  renderStackedColumn(
    slide,
    chart({
      layout: "100%",
      unitSuffix: "%",
      series: [
        { name: "A", color: "#1E3A5F" },
        { name: "B", color: "#7CB4D8" },
      ],
      columns: [
        { label: "X", values: [40, 60] },
        { label: "Y", values: [55, 45] },
      ],
    }),
  );
  assert.equal(shapes(slide, "100%").length, 0);
});

test("one stack label too wide for its column shrinks every stack label alike", async () => {
  const slide = await blankSlide();
  renderStackedColumn(
    slide,
    chart({
      widthPt: 240,
      series: [
        { name: "A", color: "#1E3A5F" },
        { name: "B", color: "#7CB4D8" },
      ],
      columns: ["1", "2", "3", "4", "5", "6"].map((label, i) => ({
        label,
        values: [95, i === 5 ? 1000 : 99],
      })),
    }),
  );
  assert.equal(font(slide, "95").size, font(slide, "1000").size);
});

test("a line label over a dark column segment turns white", async () => {
  const slide = await blankSlide();
  renderStackedColumn(
    slide,
    chart({
      decimals: 1,
      series: [
        { name: "Core", color: "#1E3A5F" },
        { name: "Margin", color: "#C00000", type: "line", labels: "all" },
      ],
      columns: ["FY24", "FY25", "FY26"].map((label, i) => ({
        label,
        values: [[7.4, 7.6, 7.8][i], [2.1, 2.5, 3.0][i]],
      })),
    }),
  );
  assert.equal(font(slide, "2.5").color, "#FFFFFF");
});

test("a cluster label as wide as its bar clears a taller neighbour", () => {
  const c = { unitW: 22, fs: 12 };
  const { dx, size } = clusterLabelSpot(c, "1.2%", { tops: [120, 60], k: 0, cx: 100 });
  assert.ok(
    dx + textWidth("1.2%", size) / 2 <= c.unitW / 2 - 1.4,
    "its ink ends short of the taller bar",
  );
});

test("a table's negative bar hangs left of zero and headers share one size", async () => {
  const slide = await blankSlide();
  renderTable(slide, {
    widthPt: 420,
    heightPt: 240,
    columns: [
      { header: "Category", kind: "text" },
      { header: "Sales ($m)", kind: "number", decimals: 0 },
      { header: "Growth", kind: "bar" },
      { header: "Assortment fit", kind: "harvey" },
    ],
    rows: [
      ["Fresh", 1840, 6.2, 0.75],
      ["Health", 640, -1.2, 0.25],
    ],
    accentColor: "#000000",
    barColor: "#D9D9D9",
  } as never);
  const bars = slide.shapes.items.filter(
    (s) => s.name?.startsWith("Rectangle") && !s.textFrame?.textRange?.text,
  );
  const [pos, neg] = bars.sort((a, b) => a.top - b.top);
  assert.ok(neg!.left + neg!.width <= pos!.left + 0.5, "the negative bar ends at the zero line");
  assert.equal(font(slide, "Category").size, font(slide, "Assortment fit").size);
});
