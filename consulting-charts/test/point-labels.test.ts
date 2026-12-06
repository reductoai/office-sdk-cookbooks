// The point-label solver against the measured results of the RADIAL-LNS research (sclp-autoresearch).
import assert from "node:assert/strict";
import test from "node:test";
import { placePoints } from "../src/core/chart/point-labels.ts";
import { type Instance, dense, multicluster, violations } from "./support/point-bench.ts";

function run(make: (n: number, seed: number) => Instance, n: number, seeds = 10) {
  let placed = 0;
  let total = 0;
  let ms = 0;
  for (let s = 1; s <= seeds; s++) {
    const inst = make(n, s);
    const t0 = performance.now();
    const out = placePoints(inst.labels, [], inst.frame);
    ms = Math.max(ms, performance.now() - t0);
    assert.deepEqual(violations(inst, out), [], `n ${n} seed ${s}`);
    placed += out.filter(Boolean).length;
    total += inst.labels.length;
  }
  return { pct: (100 * placed) / total, ms };
}

// rfast_pct of suite1_dense.csv and suite3_multicluster.csv, less a tolerance; full06_pct is the 2006 algorithm.
for (const [n, min] of [
  [32, 100],
  [44, 100],
  [66, 96],
  [82, 89],
] as const)
  test(`dense clusters of ${n} points: ${min}% placed or more`, () => {
    const { pct } = run(dense, n);
    assert.ok(pct >= min, `${pct.toFixed(1)}%`);
  });

for (const [n, min] of [
  [40, 100],
  [60, 98],
  [80, 90],
] as const)
  test(`multi-cluster of ${n} points: ${min}% placed or more (2006: 83.75% at 80)`, () => {
    const { pct } = run(multicluster, n);
    assert.ok(pct >= min, `${pct.toFixed(1)}%`);
  });

// Warm, about 7 ms at 40 points and 130 ms at 100 crowded ones (the C++ reference on the same machine: 3 ms and
// 128 ms); the bounds are five times that.
test("40 points place in a few milliseconds, 100 crowded ones in about a tenth of a second", () => {
  run(multicluster, 60, 2);
  const small = run(multicluster, 40, 3).ms;
  const crowded = run(multicluster, 100, 3).ms;
  assert.ok(small < 40, `${small.toFixed(0)} ms`);
  assert.ok(crowded < 700, `${crowded.toFixed(0)} ms`);
});

