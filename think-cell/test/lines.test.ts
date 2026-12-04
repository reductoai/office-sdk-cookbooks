import assert from "node:assert/strict";
import { test } from "node:test";
import { type LineFrame, linePoints } from "../src/core/components/lines.ts";

test("a blank line cell is a gap, not a drop to zero", () => {
  const f = {
    columns: [
      { label: "a", values: [1] },
      { label: "b", values: [null] },
      { label: "c", values: [3] },
    ],
    xAt: (ci: number) => ci * 10,
    yOfSeries: (_si: number, v: number) => 100 - v,
  } as unknown as LineFrame;
  assert.deepEqual(linePoints(f, 0), [{ x: 0, y: 99 }, null, { x: 20, y: 97 }]);
});
