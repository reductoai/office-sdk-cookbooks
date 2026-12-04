import assert from "node:assert/strict";
import { test } from "node:test";
import { partitionEnds } from "../src/core/components/bubble.ts";

const g = {
  plotX: 0,
  plotY: 0,
  plotW: 100,
  plotH: 100,
  plotR: 100,
  plotB: 100,
  xOf: (v: number) => v,
  yOf: (v: number) => 100 - v,
} as never;

test("a tilted scatter partition runs edge to edge through its two end values", () => {
  assert.deepEqual(partitionEnds({ y: [20, 60] }, g), [
    { x: 0, y: 80 },
    { x: 100, y: 40 },
  ]);
});

test("a partition leaving the plot is clipped at its edge", () => {
  const ends = partitionEnds({ y: [50, 150] }, g)!;
  assert.deepEqual(ends[0], { x: 0, y: 50 });
  assert.equal(Math.round(ends[1].x), 50);
  assert.equal(ends[1].y, 0);
  assert.equal(partitionEnds({ x: [200, 300] }, g), null);
});
