import assert from "node:assert/strict";
import { test } from "node:test";
import { bridgeGaps } from "../src/core/components/lines.ts";

test("Interpolate bridges an interior blank straight between its neighbours, never the ends", () => {
  const pts = bridgeGaps([null, { x: 0, y: 10 }, null, null, { x: 30, y: 40 }, null]);
  assert.equal(pts[0], null);
  assert.deepEqual(pts[2], { x: 10, y: 20 });
  assert.deepEqual(pts[3], { x: 20, y: 30 });
  assert.equal(pts[5], null);
});
