import assert from "node:assert/strict";
import { test } from "node:test";
import { niceFloor as sizeKey } from "../src/core/chart/scale.ts";

test("the size legend samples a round value under the largest bubble", () => {
  assert.equal(sizeKey(320), 200);
  assert.equal(sizeKey(10), 10);
  assert.equal(sizeKey(0.7), 0.5);
});
