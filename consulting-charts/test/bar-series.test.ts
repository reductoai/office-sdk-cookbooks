import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { insertChart } from "../src/core/index.ts";
import { spread } from "../src/core/chart/index.ts";

test("names packed in a row keep their order, do not overlap and stay centred on their segments", () => {
  const items = [
    { y: 107, h: 52 },
    { y: 157, h: 50 },
    { y: 179, h: 52 },
  ];
  spread(items, 0, 70);
  for (const [i, b] of items.slice(1).entries())
    assert.ok(b.y - items[i]!.y >= (b.h + items[i]!.h) / 2 - 1e-9);
  // One block, least squares: its mean stays at the segments' mean.
  assert.ok(Math.abs(items.reduce((s, i) => s + i.y, 0) / 3 - (107 + 157 + 179) / 3) < 1e-9);
});

test("a stacked bar puts the first series at the axis and names the series above its first bar", async () => {
  const deck = await PowerPointPresentation.create();
  await insertChart(deck, {
    kind: "stackedColumn",
    state: {
      orientation: "bar",
      series: [
        { name: "Series 1", color: "#196B24" },
        { name: "Series 2", color: "#E97132" },
      ],
      columns: [
        { label: "A", values: [15, 5] },
        { label: "B", values: [22, 4] },
      ],
    },
  } as any);
  const shapes: any[] = [];
  const walk = (xs: any[]) =>
    xs.forEach((x) => (x.type === "Group" ? walk(x.group.shapes.items) : shapes.push(x)));
  walk(deck.slides.items[0]!.shapes.items);
  const text = (s: any) => {
    try {
      return s.textFrame.textRange.text as string;
    } catch {
      return "";
    }
  };
  const at = (t: string) => shapes.find((s) => text(s) === t)!;
  const [s1, s2, v15, v5] = ["Series 1", "Series 2", "15", "5"].map(at);
  assert.ok(v15.left < v5.left, "the first series sits at the axis");
  assert.ok(
    s1.left < s2.left && s1.top + s1.height <= v15.top,
    "names in a row above the first bar",
  );
});
