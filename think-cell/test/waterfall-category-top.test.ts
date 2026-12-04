import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_WATERFALL, waterfallPoints } from "../src/core/components/waterfall.ts";

test("category names dragged above a waterfall push its columns down as a group", () => {
  const below = waterfallPoints(DEFAULT_WATERFALL);
  const above = waterfallPoints({ ...DEFAULT_WATERFALL, categoryAxis: "top" });
  const lowest = (ps: typeof below) => Math.max(...ps.map((p) => p.y));
  const highest = (ps: typeof below) => Math.min(...ps.map((p) => p.y));
  assert.ok(highest(above) > highest(below));
  assert.ok(lowest(above) > lowest(below));
  assert.deepEqual(
    above.map((p) => p.x),
    below.map((p) => p.x),
  );
});
