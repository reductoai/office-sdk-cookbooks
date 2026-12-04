import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import {
  DEFAULT_STACKED_COLUMN,
  sameScale,
  valueScaleOf,
  type StackedColumnState,
} from "../src/core/components/stacked-column.ts";

const small: StackedColumnState = {
  ...DEFAULT_STACKED_COLUMN,
  widthPt: 420,
  columns: DEFAULT_STACKED_COLUMN.columns.map((c) => ({
    ...c,
    values: c.values.map((v) => v / 4),
  })),
};
const big: StackedColumnState = { ...DEFAULT_STACKED_COLUMN, widthPt: 420 };

test("Same Scale gives two charts one length per unit", () => {
  assert.ok(valueScaleOf(small)! > valueScaleOf(big)! * 2);
  const [a, b] = sameScale([small, big]);
  const ka = valueScaleOf(a!)!;
  const kb = valueScaleOf(b!)!;
  assert.ok(Math.abs(ka - kb) / kb < 0.02, `${ka} vs ${kb}`);
  assert.ok(a!.axisMax! > 0);
});

test("Same Scale leaves a 100% chart alone", () => {
  const pct: StackedColumnState = { ...big, layout: "100%" };
  const [, p] = sameScale([small, pct]);
  assert.equal(p!.axisMax, undefined);
});
