import assert from "node:assert/strict";
import { test } from "node:test";
import { textWidth } from "../src/core/components/shared.ts";
import { segmentMeets } from "../src/core/components/lines.ts";
import { clusterLabelSpot } from "../src/core/components/stacked-column.ts";

test("text width follows Arial's advances: % and capitals run wider than digits", () => {
  assert.ok(Math.abs(textWidth("58%", 10) - (556 * 2 + 889) / 100) < 1e-9);
  assert.ok(textWidth("WM", 10) > textWidth("11", 10) * 1.5);
});

test("a cluster label wider than its bar slides off a taller neighbour instead of climbing", () => {
  const c = { unitW: 20, fs: 14 };
  // Left neighbour taller (smaller y), right neighbour lower.
  const spot = clusterLabelSpot(c, "€121m", { tops: [100, 200, 260], k: 1, cx: 50 });
  assert.equal(spot.y, 200);
  assert.ok(spot.dx > 0);
});

test("a cluster label boxed in by taller neighbours rises above them", () => {
  const c = { unitW: 20, fs: 14 };
  const spot = clusterLabelSpot(c, "€121m", { tops: [100, 200, 150], k: 1, cx: 50 });
  assert.equal(spot.y, 98);
  assert.equal(spot.dx, 0);
});

test("a cluster label clears one already placed", () => {
  const c = { unitW: 20, fs: 14 };
  const placed = [{ left: 30, right: 70, top: 180, bottom: 197 }];
  const spot = clusterLabelSpot(c, "€96m", { tops: [300, 200, 300], k: 1, cx: 50, placed });
  const w = textWidth("€96m", spot.size);
  const left = 50 + spot.dx - w / 2;
  assert.ok(left >= 72 || spot.y <= 180);
});

test("a line segment meets a label box only when it passes through it", () => {
  const box = { left: 10, top: 10, width: 20, height: 10 };
  assert.ok(segmentMeets({ x: 0, y: 0 }, { x: 40, y: 30 }, box));
  assert.ok(!segmentMeets({ x: 0, y: 0 }, { x: 40, y: 5 }, box));
  assert.ok(!segmentMeets({ x: 35, y: 0 }, { x: 35, y: 30 }, box));
});
