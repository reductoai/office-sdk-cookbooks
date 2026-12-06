import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { renderStackedColumn } from "../src/core/components/column/index.ts";
import { renderWaterfall } from "../src/core/components/waterfall.ts";
import { DEFAULT_PROCESS_FLOW, renderProcessFlow } from "../src/core/components/process-flow.ts";
import { computeSankey } from "../src/core/components/sankey.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

type Slide = Awaited<ReturnType<typeof blankSlide>>;
const shape = (slide: Slide, t: string) =>
  slide.shapes.items.find((x) => x.textFrame?.textRange?.text === t)!;

test("a waterfall step too thin for its value labels it above a rise and below a fall", async () => {
  const slide = await blankSlide();
  renderWaterfall(slide, {
    widthPt: 700,
    heightPt: 320,
    series: [{ name: "Cost", color: "#1E3A5F" }],
    totalColor: "#2563EB",
    columns: [
      { label: "Budget", kind: "step", values: [212] },
      { label: "Freight", kind: "step", values: [6.4] },
      { label: "Hedge", kind: "step", values: [-1.6] },
      { label: "Actual", kind: "total" },
    ],
    arrows: [],
  } as never);
  const up = shape(slide, "6.4");
  const down = shape(slide, "-1.6");
  assert.ok(up && down, "thin steps keep their labels");
  assert.ok(down.top > up.top + up.height - 4, "the fall's label hangs below its bar");
});

test("sankey ribbons leave a node in the order of their far ends", () => {
  const { nodes, slots } = computeSankey({
    widthPt: 700,
    heightPt: 400,
    links: [
      { source: "Other", target: "High DC", value: 30 },
      { source: "Plant", target: "Low DC", value: 40 },
      { source: "Plant", target: "High DC", value: 5 },
    ],
  });
  assert.ok(nodes.get("High DC")!.rect.top < nodes.get("Low DC")!.rect.top);
  const [low, high] = [...slots.entries()].filter(([l]) => l.source === "Plant").map(([, s]) => s);
  assert.ok(high!.y0 < low!.y0, "the ribbon to the higher node leaves from the top");
});

test("process groups side by side in one lane leave a gap between them", async () => {
  const slide = await blankSlide();
  renderProcessFlow(slide, {
    ...DEFAULT_PROCESS_FLOW,
    steps: [{ label: "A" }, { label: "B" }, { label: "C" }],
    groups: [
      { label: "Wave one", from: "A", to: "B" },
      { label: "Wave two", from: "C", to: "C" },
    ],
  });
  const one = shape(slide, "Wave one");
  const two = shape(slide, "Wave two");
  assert.ok(one.left + one.width <= two.left - 3, "the bars do not touch");
});

test("area chart totals sit clear of a sloping top edge", async () => {
  const slide = await blankSlide();
  const totals = [230, 253, 283, 273];
  renderStackedColumn(slide, {
    widthPt: 400,
    heightPt: 320,
    area: true,
    showTotals: true,
    series: [{ name: "Backlog", color: "#1E3A5F" }],
    columns: ["Jan", "Feb", "Mar", "Apr"].map((label, i) => ({ label, values: [totals[i]!] })),
    segmentLabels: "none",
    legendPosition: "none",
    cagrArrows: [],
    diffArrows: [],
  });
  const jan = shape(slide, "230");
  const mid = (s: ReturnType<typeof shape>) => s.top + s.height / 2;
  const [y0, y250] = [mid(shape(slide, "0")), mid(shape(slide, "250"))];
  const yOf = (v: number) => y0 + ((y250 - y0) * v) / 250;
  const [xJan, xFeb] = [shape(slide, "Jan"), shape(slide, "Feb")].map((s) => s.left + s.width / 2);
  const right = jan.left + jan.width / 2 + 12;
  const edge = yOf(230) + ((yOf(253) - yOf(230)) * (right - xJan!)) / (xFeb! - xJan!);
  // The edge climbs toward Feb, so Jan's label rises above it rather than sit on its own point.
  assert.ok(jan.top + jan.height <= edge, "the label clears the rising edge");
});
