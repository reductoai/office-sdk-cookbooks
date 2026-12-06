import assert from "node:assert/strict";
import { test } from "node:test";
import { lineWidth, segmentMeetsRect } from "../src/core/chart/index.ts";
const segmentMeets = (a: { x: number; y: number }, b: { x: number; y: number }, r: { left: number; top: number; width: number; height: number }) => segmentMeetsRect([a, b], r);

test("text width scales with size; capitals and bold run wider than digits", () => {
  assert.ok(Math.abs(lineWidth("58%", { size: 20 }) - 2 * lineWidth("58%", { size: 10 })) < 1e-9);
  assert.ok(lineWidth("WM", { size: 10 }) > lineWidth("11", { size: 10 }) * 1.5);
  assert.ok(lineWidth("Activity", { size: 10, bold: true }) > lineWidth("Activity", { size: 10 }));
});

test("a line segment meets a label box only when it passes through it", () => {
  const box = { left: 10, top: 10, width: 20, height: 10 };
  assert.ok(segmentMeets({ x: 0, y: 0 }, { x: 40, y: 30 }, box));
  assert.ok(!segmentMeets({ x: 0, y: 0 }, { x: 40, y: 5 }, box));
  assert.ok(!segmentMeets({ x: 35, y: 0 }, { x: 35, y: 30 }, box));
});
