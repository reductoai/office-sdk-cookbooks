import assert from "node:assert/strict";
import { test } from "node:test";
import { broken, linear, log, niceStep, scale } from "../src/core/chart/scale.ts";

const round = (vs: number[]) => vs.map((v) => Math.round(v * 1e6) / 1e6);

test("nice steps are 1, 2, 2.5 or 5 times a power of ten", () => {
  assert.deepEqual([0.3, 1.7, 2.2, 4, 7, 0.011].map(niceStep), [0.5, 2, 2.5, 5, 10, 0.02]);
});

test("a linear axis brackets its data with at most the asked number of intervals", () => {
  for (const [lo, hi, n] of [[0.3, 9.7, 5], [-12, 47, 4], [1000, 1003, 6], [0, 0.07, 3]] as const) {
    const d = linear(lo, hi, n);
    assert.ok(d.min <= lo && d.max >= hi, `${lo}..${hi}`);
    assert.ok(d.ticks.length - 1 <= n + 1, `${d.ticks}`);
    assert.equal(d.ticks[0], d.min);
  }
  assert.equal(linear(3, 10, 5, { zero: true }).min, 0);
  assert.ok(linear(95, 100, 5, { zero: true }).min > 0, "a narrow spread far from zero does not start at zero");
  assert.deepEqual([linear(0, 10, 5, { min: -1, max: 5 }).min, linear(0, 10, 5, { min: -1, max: 5 }).max], [-1, 5]);
});

test("a log axis runs between powers of ten with a tick per decade", () => {
  const a = log(3, 820);
  assert.deepEqual([a.min, a.max], [1, 1000]);
  assert.deepEqual(a.ticks, [1, 10, 100, 1000]);
  assert.deepEqual(log(0.2, 0.7).ticks, [0.1, 0.2, 0.5, 1]);
  assert.deepEqual([log(0, 0).min, log(0, 0).max], [1, 10]);
});

test("a broken axis ticks up to the break, then labels the outlier above a gap of the asked size", () => {
  const d = broken(0.6, 3.2, { from: 1.2, to: 3.2 }, 6, 225, 10);
  assert.deepEqual(round(d.ticks), [0, 0.2, 0.4, 0.6, 0.8, 1, 3.2]);
  const s = scale(d, 225, 0);
  assert.ok(Math.abs(s.map(1.2) - s.map(3.2) - 10) < 1e-6);
  assert.ok(s.map(3.2) >= -1e-6, "the outlier stays on the plot");
});
