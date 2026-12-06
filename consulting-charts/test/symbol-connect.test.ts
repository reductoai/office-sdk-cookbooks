import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_HARVEY_BALL } from "../src/core/components/index.ts";
import { connectPoints } from "../src/core/components/connector.ts";

test("a connector meets a symbol at the drawn symbol, not its wider frame", () => {
  const state = { ...DEFAULT_HARVEY_BALL, widthPt: 400, heightPt: 200 };
  const pts = connectPoints("reducto.symbol", state);
  const left = pts.find((p) => p.id === "box:l")!;
  const right = pts.find((p) => p.id === "box:r")!;
  assert.ok(left.x > 0 && right.x < 400, "ends inside the frame");
  assert.equal((left.x + right.x) / 2, 200, "centred");
  assert.equal(left.y, 100);
  assert.equal(new Set(pts.map((p) => p.id)).size, pts.length, "each point once");
});
