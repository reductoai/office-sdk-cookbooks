import assert from "node:assert/strict";
import { test } from "node:test";
import { logActive, logRange } from "../src/core/components/stacked-column.ts";

test("a log axis begins and ends at powers of ten around the positive values", () => {
  assert.deepEqual(logRange([3, 45, 820]), { lo: 1, hi: 1000 });
  assert.deepEqual(logRange([0.2, 7]), { lo: 0.1, hi: 10 });
  assert.deepEqual(logRange([-5, 0, 10]), { lo: 10, hi: 100 });
});

test("a stack of several series stays linear, as in think-cell", () => {
  const state = { logScale: true } as never;
  assert.equal(logActive({ state, is100: false, clustered: false, order: [0] }), true);
  assert.equal(logActive({ state, is100: false, clustered: false, order: [0, 1] }), false);
  assert.equal(logActive({ state, is100: false, clustered: true, order: [0, 1] }), true);
  assert.equal(logActive({ state, is100: true, clustered: false, order: [0] }), false);
});
