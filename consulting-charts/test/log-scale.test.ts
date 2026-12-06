import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_STACKED_COLUMN, type StackedColumnState, columnScene } from "../src/core/components/column/index.ts";

const logOf = (s: Partial<StackedColumnState>) => {
  const m = columnScene({ ...DEFAULT_STACKED_COLUMN, logScale: true, cagrArrows: [], diffArrows: [], ...s }).marks.find((k) => k.kind === "native");
  if (m?.kind !== "native" || m.chart.type !== "bars") return undefined;
  // On a log axis equal ratios are equal lengths: a series' plotted step from x to y is log10(y / x).
  const k = m.chart.series.length - 1;
  const [px, py] = m.chart.series[k]!.values as number[];
  const [vx, vy] = (s.columns ?? two.columns).map((c) => c.values[k]!);
  return Math.abs(py! - px! - Math.log10(vy! / vx!)) < 1e-9;
};
const two = { series: [{ name: "a", color: "#000" }, { name: "b", color: "#999" }], columns: [{ label: "x", values: [3, 40] }, { label: "y", values: [80, 900] }] };

test("a stack of several series stays linear; one series or a cluster gets the log axis", () => {
  assert.equal(logOf({ ...two, series: [two.series[0]!], columns: two.columns.map((c) => ({ ...c, values: [c.values[0]!] })) }), true);
  assert.equal(logOf(two), false);
  assert.equal(logOf({ ...two, layout: "clustered" }), true);
  assert.equal(logOf({ ...two, layout: "100%" }), false);
});

test("a log axis is dropped when a value is not positive", () => {
  assert.equal(logOf({ ...two, layout: "clustered", columns: [{ label: "x", values: [-5, 40] }, { label: "y", values: [80, 900] }] }), false);
});
