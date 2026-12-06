import assert from "node:assert/strict";
import { test } from "node:test";
import { partitionEnds } from "../src/core/components/bubble.ts";

const plot = { left: 0, top: 0, width: 100, height: 100 };
const x = (v: number) => v;
const y = (v: number) => 100 - v;

test("a tilted scatter partition runs edge to edge through its two end values", () => {
  assert.deepEqual(partitionEnds({ y: [20, 60] }, plot, x, y), [
    { x: 0, y: 80 },
    { x: 100, y: 40 },
  ]);
});

test("a partition leaving the plot is clipped at its edge", () => {
  const ends = partitionEnds({ y: [50, 150] }, plot, x, y)!;
  assert.deepEqual(ends[0], { x: 0, y: 50 });
  assert.equal(Math.round(ends[1].x), 50);
  assert.equal(ends[1].y, 0);
  assert.equal(partitionEnds({ x: [200, 300] }, plot, x, y), null);
});

test("a partition may end inside the plot, at a value pair or on a named point", () => {
  const pts = [{ label: "A", x: 40, y: 70, size: 1, group: "g" }];
  assert.deepEqual(partitionEnds({ from: [0, 20], to: "A" }, plot, x, y, pts), [
    { x: 0, y: 80 },
    { x: 40, y: 30 },
  ]);
  assert.equal(partitionEnds({ from: [0, 20], to: "missing" }, plot, x, y, pts), null);
});
