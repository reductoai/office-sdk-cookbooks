import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  DEFAULT_CLUSTERED_COLUMN,
  DEFAULT_GANTT,
  DEFAULT_LINE_CHART,
  sampleFree,
} from "../src/core/index.ts";
import { renderStackedColumn } from "../src/core/components/stacked-column.ts";
import { DEFAULT_BUBBLE_MATRIX, renderBubble } from "../src/core/components/bubble.ts";
import { DEFAULT_MEKKO, renderMekko } from "../src/core/components/mekko.ts";
import { DEFAULT_TABLE, renderTable } from "../src/core/components/table.ts";
import { cagrPeriods, textWidth } from "../src/core/components/shared.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

type Slide = Awaited<ReturnType<typeof blankSlide>>;
const shapes = (slide: Slide, t: string) =>
  slide.shapes.items.filter((x) => x.textFrame?.textRange?.text === t);
const one = (slide: Slide, t: string) => shapes(slide, t)[0]!;

test("CAGR counts years between year labels, else category steps", () => {
  assert.equal(cagrPeriods("2024", "2030E", 3), 6);
  assert.equal(cagrPeriods("FY2022", "FY2025", 3), 3);
  assert.equal(cagrPeriods("Q1", "Q4", 3), 3);
});

test("a clustered bar's negative label stays right of the category names", async () => {
  const slide = await blankSlide();
  renderStackedColumn(
    slide as never,
    {
      ...DEFAULT_CLUSTERED_COLUMN,
      widthPt: 864,
      heightPt: 392,
      orientation: "bar",
      series: [
        { name: "Us", color: "#1E3A5F" },
        { name: "Peers", color: "#2E6F9E" },
      ],
      columns: [
        { label: "Immunology", values: [18.4, 9.1] },
        { label: "Cardiovascular and metabolic", values: [-12.8, -2.6] },
      ],
      decimals: 1,
      unitPrefix: "",
      unitSuffix: "%",
    } as never,
  );
  const cat = one(slide, "Cardiovascular and metabolic");
  assert.ok(one(slide, "-12.8%").left >= cat.left + cat.width - 0.5);
});

test("a bubble label pushed back into the plot does not cover its own bubble", async () => {
  const slide = await blankSlide();
  const pt = (label: string, x: number, y: number, size: number, group = "A") => ({
    label,
    x,
    y,
    size,
    group,
  });
  renderBubble(slide as never, {
    ...DEFAULT_BUBBLE_MATRIX,
    widthPt: 864,
    heightPt: 412,
    xAxisTitle: "Probability of success (%)",
    yAxisTitle: "Peak sales (USD bn)",
    xSuffix: "%",
    ySuffix: "",
    sizePrefix: "",
    sizeSuffix: "",
    sizeTitle: "rNPV (USD bn)",
    xSplit: 50,
    ySplit: 1.5,
    quadrants: { bottomRight: "Solid contributors" },
    groups: [
      { name: "A", color: "#1E3A5F" },
      { name: "B", color: "#7CB4D8" },
    ],
    points: [
      pt("HLD-201 (atopic dermatitis)", 72, 3.4, 4.1),
      pt("HLD-118 (ulcerative colitis)", 64, 2.8, 3.0),
      pt("HLD-305 ADC (NSCLC)", 34, 2.6, 1.4),
      pt("HLD-410 (Alzheimer's)", 9, 4.5, 0.7, "B"),
      pt("HLD-330 (AML)", 58, 0.6, 0.5),
      pt("HLD-415 (migraine)", 80, 0.9, 1.0, "B"),
    ],
  });
  const mid = (t: string) => one(slide, t).left + one(slide, t).width / 2;
  const midY = (t: string) => one(slide, t).top + one(slide, t).height / 2;
  const cx = mid("80%");
  const cy = midY("0") + ((midY("2") - midY("0")) * 0.9) / 2;
  // The bubble's radius is about 20pt here; the label box stays clear of it.
  const b = one(slide, "HLD-415 (migraine)");
  const dx = cx - Math.max(b.left, Math.min(cx, b.left + b.width));
  const dy = cy - Math.max(b.top, Math.min(cy, b.top + b.height));
  assert.ok(Math.hypot(dx, dy) >= 20, String(Math.hypot(dx, dy)));
});

test("table text columns size to their text and do not wrap short cells", async () => {
  const slide = await blankSlide();
  renderTable(slide as never, {
    ...DEFAULT_TABLE,
    widthPt: 864,
    columns: [
      { header: "Asset", kind: "text" },
      { header: "Dosing", kind: "text" },
      { header: "Efficacy", kind: "bar" },
    ],
    rows: [
      ["HLD-201", "Q12W SC", 71],
      ["Lebrikizumab", "Q4W SC", 59],
    ],
  });
  const cell = one(slide, "Q12W SC");
  assert.ok(cell.width >= textWidth("Q12W SC", 14));
});

test("a line with blank last cells is named at its last value", async () => {
  const slide = await blankSlide();
  renderStackedColumn(
    slide as never,
    {
      ...DEFAULT_LINE_CHART,
      widthPt: 864,
      heightPt: 392,
      legendPosition: "series",
      series: [
        { name: "Plan", color: "#1E3A5F", type: "line", marker: "none" },
        { name: "Actual", color: "#2E6F9E", type: "line", marker: "circle" },
      ],
      columns: ["Jan", "Feb", "Mar", "Apr"].map((label, i) => ({
        label,
        values: [[100, 200, 300, 400][i]!, [80, 150, null, null][i]!],
      })),
      unitPrefix: "",
      unitSuffix: "",
    } as never,
  );
  const plan = one(slide, "Plan");
  const actual = one(slide, "Actual");
  // Actual ends at 150, below Plan's 400 but well above the axis at 0.
  assert.ok(actual.top > plan.top + 40);
  const zero = shapes(slide, "0")[0];
  if (zero) assert.ok(actual.top + actual.height < zero.top - 40);
});

test("a gantt built through the API does not inherit the sample's shaded holidays", () => {
  assert.deepEqual(sampleFree(DEFAULT_GANTT).shading, []);
});

test("a mekko honours set decimals for its totals", async () => {
  const slide = await blankSlide();
  renderMekko(
    slide as never,
    {
      ...DEFAULT_MEKKO,
      decimals: 1,
      unitPrefix: "",
      unitSuffix: "",
      columns: [
        { label: "US", values: [9.8, 1.1, 1.6, 0.3] },
        { label: "China", values: [0.8, 0.05, 0.3, 0.1] },
      ],
    } as never,
  );
  assert.equal(shapes(slide, "12.80").length, 0);
  assert.equal(shapes(slide, "12.8").length, 1);
});
