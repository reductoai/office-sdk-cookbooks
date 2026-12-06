import { test } from "node:test";
import assert from "node:assert/strict";
import { autoScale } from "../src/sheet/datasheet.ts";
import { DEFAULT_STACKED_COLUMN } from "../src/core/components/index.ts";

test("replacing the data puts the axis break and axis range back to automatic", () => {
  const state = {
    ...DEFAULT_STACKED_COLUMN,
    valueBreak: { from: 25, to: 185 },
    axisMin: 0,
    axisMax: 400,
    secondaryAxisMin: 1,
    secondaryAxisMax: 9,
  };
  const next = autoScale(state);
  for (const key of ["valueBreak", "axisMin", "axisMax", "secondaryAxisMin", "secondaryAxisMax"]) assert.ok(!(key in next), key);
  assert.equal(next.series, state.series);
  assert.equal(state.axisMax, 400);
});

test("a bubble chart's x and y ranges and its y break reset too", () => {
  const next = autoScale({ xMin: 0, xMax: 10, yMin: 1, yMax: 5, yBreak: { from: 2, to: 3 }, title: "t" });
  assert.deepEqual(next, { title: "t" });
});
