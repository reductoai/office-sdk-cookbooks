import assert from "node:assert/strict";
import test from "node:test";
import { weightedFit } from "../src/core/components/bubble.ts";

const pt = (x: number, y: number, size: number) => ({ label: "", x, y, size, group: "" });

test("the bubble trendline weights each point by its size", () => {
  const fit = weightedFit([pt(0, 0, 1), pt(1, 1, 1), pt(2, 0, 100)]);
  assert.ok(fit);
  const flat = weightedFit([pt(0, 0, 1), pt(1, 1, 1), pt(2, 0, 1)]);
  assert.ok(flat);
  assert.ok(fit.slope < flat.slope, "a heavy point pulls the line toward itself");
});

test("an exact line fits regardless of weights", () => {
  const fit = weightedFit([pt(0, 1, 3), pt(1, 3, 7), pt(2, 5, 1)]);
  assert.ok(fit);
  assert.ok(Math.abs(fit.slope - 2) < 1e-9 && Math.abs(fit.intercept - 1) < 1e-9);
});
