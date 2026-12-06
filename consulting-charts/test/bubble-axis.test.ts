import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { bubbleScene, renderBubble } from "../src/core/components/bubble.ts";
import { discMeetsRect, flatten, nearestIn, texts } from "../src/core/chart/index.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

// "15 Bubble": a 225pt plot runs 0.0-2.5 and 0.0-3.5 every 0.5, framed, with no legend for one series.
test("a bubble chart's axes tick every 0.5 to the first tick past its bubbles, framed, with no legend", async () => {
  const slide = await blankSlide();
  renderBubble(slide as never, {
    widthPt: 300,
    heightPt: 282,
    fontSize: 14,
    xAxisTitle: "X Axis",
    yAxisTitle: "Y Axis",
    groups: [{ name: "Series 1", color: "#1E5F8A" }],
    points: [
      { label: "A", x: 0.5, y: 0.6, size: 5.3, group: "Series 1" },
      { label: "B", x: 2.3, y: 3.2, size: 1, group: "Series 1" },
      { label: "C", x: 1.7, y: 1.2, size: 8, group: "Series 1" },
    ],
  });
  const texts = slide.shapes.items.map((x) => x.textFrame?.textRange?.text).filter(Boolean);
  for (const t of ["0.0", "2.5", "3.5"]) assert.ok(texts.includes(t), t);
  assert.ok(!texts.includes("3.0") || texts.filter((t) => t === "3.0").length === 1);
  assert.ok(!texts.includes("4.0") && !texts.includes("Series 1"), texts.join("|"));
  assert.equal(slide.shapes.items.filter((x) => x.type === "Line").length >= 4, true);
  const x = slide.shapes.items.find((s) => s.textFrame?.textRange?.text === "X Axis")!;
  const zero = slide.shapes.items.find((s) => s.textFrame?.textRange?.text === "2.5")!;
  assert.ok(x.left > zero.left + zero.width / 2, "x title right of the axis end");
});

// Axis side: value labels dragged right, the x title moves to the left end.
test("right-hand value labels stand past the plot and move the x title left", async () => {
  const slide = await blankSlide();
  renderBubble(slide as never, {
    widthPt: 300,
    heightPt: 282,
    fontSize: 14,
    xAxisTitle: "X Axis",
    yAxisTitle: "Y Axis",
    yLabelSide: "right",
    groups: [{ name: "Series 1", color: "#1E5F8A" }],
    points: [{ label: "A", x: 0.5, y: 0.6, size: 5.3, group: "Series 1" }],
  });
  const zeros = slide.shapes.items.filter((s) => s.textFrame?.textRange?.text === "0.0");
  const [xZero, yZero] = [...zeros].sort((p, q) => p.left - q.left);
  const title = slide.shapes.items.find((s) => s.textFrame?.textRange?.text === "X Axis")!;
  assert.ok(title.left + title.width < xZero!.left + xZero!.width / 2, "x title left of the plot");
  assert.ok(yZero!.left > xZero!.left + 150, "the value label stands right of the plot");
});

// Axis break: a big bubble crowds the small top bubble's label.
test("a label crowded by another bubble keeps off it, next to its own bubble or on a leader to it", () => {
  const scene = bubbleScene({
    widthPt: 300,
    heightPt: 282,
    fontSize: 14,
    xAxisTitle: "X Axis",
    yAxisTitle: "Y Axis",
    bubbleScale: 172,
    yLabelSide: "right",
    yBreak: { from: 1.2, to: 3.2 },
    groups: [{ name: "S", color: "#1E5F8A" }],
    points: [
      { label: "Small", x: 2.3, y: 3.2, size: 1, group: "S" },
      { label: "Big", x: 1.7, y: 1.2, size: 8, group: "S" },
    ],
  });
  const discs = flatten(scene.marks).flatMap((m) => (m.kind === "disc" && m.role === "bubble" ? [m] : []));
  const label = texts(scene).find((t) => t.lines.join(" ") === "Small")!;
  const own = discs.find((d) => d.key === label.key)!;
  const big = discs.find((d) => d.key !== label.key)!;
  assert.ok(!discMeetsRect(big.disc, label.box), "label covers the other bubble");
  const leader = flatten(scene.marks).find((m) => m.role === "leader" && m.key === label.key);
  const gap = Math.hypot(...(["x", "y"] as const).map((k) => nearestIn(label.box, own.disc)[k] - own.disc[k])) - own.disc.r;
  assert.ok(leader || gap < 14, `label ${gap.toFixed(1)}pt from its bubble with no leader`);
});
