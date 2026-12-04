import assert from "node:assert/strict";
import { test } from "node:test";
import type { Slide } from "@reductoai/pptx/officejs";
import { addManagedLegend, managedLegendHeight } from "../src/core/components/primitives.ts";
import { type StackedColumnState, clearOfLines } from "../src/core/components/stacked-column.ts";

function fakeSlide(boxes: { top: number; height: number }[]): Slide {
  const shape = () => ({ fill: { setSolidColor() {}, clear() {} }, lineFormat: {} });
  return {
    shapes: {
      addGeometricShape: shape,
      addLine: shape,
      addTextBox: (_t: string, box: { top: number; height: number }) => {
        boxes.push(box);
        return { ...shape(), textFrame: { textRange: { paragraphFormat: {}, font: {} } } };
      },
    },
  } as unknown as Slide;
}

test("a grid legend row grows to its wrapped label, so the next row sits below it", () => {
  const items = [
    { name: "Open-end investment funds", color: "#f00" },
    { name: "Closed-end investment funds", color: "#ccc" },
    { name: "Individual ptf mgmt – institutional", color: "#333" },
    { name: "Individual ptf mgmt – retail", color: "#900" },
  ];
  const opts = { layout: "grid2" as const, fontSize: 14 };
  const boxes: { top: number; height: number }[] = [];
  const h = addManagedLegend(fakeSlide(boxes), items, { left: 0, top: 0, width: 300 }, opts);
  assert.equal(h, managedLegendHeight(items, 300, opts));
  assert.ok(boxes[2]!.top >= boxes[0]!.top + boxes[0]!.height);
  assert.ok(boxes[0]!.height > 19, "the wrapped first row is taller than one line");
  const wide = managedLegendHeight(items, 2000, opts);
  assert.ok(wide < h);
});

test("a column total clears a line point and its label at the bar's top", () => {
  const c = {
    bar: false,
    fs: 10,
    columns: [{ label: "a", values: [100, 48] }],
    series: [{ name: "s" }, { name: "m", labels: "all" }],
    lines: [1],
    yOfSeries: () => 50,
  } as unknown as Parameters<typeof clearOfLines>[0];
  const col = c.columns[0] as StackedColumnState["columns"][number];
  const y = clearOfLines(c, col, 52);
  assert.ok(y <= 50 - 4 - 12, `total sits above the point label, got ${y}`);
  assert.equal(clearOfLines(c, col, 120), 120, "a total well below the point stays put");
});
