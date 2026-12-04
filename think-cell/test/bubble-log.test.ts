import assert from "node:assert/strict";
import { test } from "node:test";
import { axisValues, logAxis } from "../src/core/components/bubble.ts";

test("a bubble log axis runs between powers of ten with a tick per decade", () => {
  const a = logAxis(3, 820, 0);
  assert.deepEqual([a.min, a.max], [1, 1000]);
  assert.deepEqual(axisValues(a), [1, 10, 100, 1000]);
  assert.deepEqual(axisValues(logAxis(0.2, 0.7, 0)), [0.1, 0.2, 0.5, 1]);
  assert.deepEqual([logAxis(0, 0, 0).min, logAxis(0, 0, 0).max], [1, 10]);
});
