import assert from "node:assert/strict";
import { test } from "node:test";
import { texts } from "../src/core/chart/scene.ts";
import { DEFAULT_WATERFALL, waterfallScene, type WaterfallState } from "../src/core/components/waterfall.ts";
import { validateChartSpec } from "../src/core/validate.ts";

const UP = "#16A34A";
const DOWN = "#DC2626";
const STATE: WaterfallState = {
  ...DEFAULT_WATERFALL,
  arrows: [],
  series: [{ name: "Sales", color: "#64748B" }],
  totalColor: "#1E3A5F",
  columns: [
    { label: "2024", kind: "step", values: [100] },
    { label: "Price", kind: "step", values: [12] },
    { label: "Volume", kind: "step", values: [-7] },
    { label: "Mix", kind: "step", values: [4] },
    { label: "2025", kind: "total" },
  ],
};
const native = (s: WaterfallState) => waterfallScene(s).marks.find((m) => m.kind === "native") as any;
const fills = (s: WaterfallState) => Object.fromEntries(native(s).drawn.filter((m: any) => m.role === "bar").map((m: any) => [m.key, m.fill]));

test("stepColors fill rises and falls by sign; the start and the total keep their colours", () => {
  const s = { ...STATE, stepColors: { increase: UP, decrease: DOWN } };
  assert.deepEqual(fills(s), { c0s0: "#64748B", c1s0: UP, c2s0: DOWN, c3s0: UP, c4s1: "#1E3A5F" });
  const series = native(s).chart.series.filter((x: any) => x.color);
  assert.deepEqual(new Set(series.map((x: any) => x.color)), new Set([UP, DOWN]), "the native chart draws the same colours");
});

test("without stepColors every piece keeps its series colour", () => {
  assert.deepEqual(fills(STATE), { c0s0: "#64748B", c1s0: "#64748B", c2s0: "#64748B", c3s0: "#64748B", c4s1: "#1E3A5F" });
});

test("a stacked step colours each piece by its own sign", () => {
  const s: WaterfallState = {
    ...STATE,
    series: [{ name: "A", color: "#111111" }, { name: "B", color: "#999999" }],
    columns: [{ label: "S", kind: "step", values: [10, 5] }, { label: "Mixed", kind: "step", values: [5, -2] }, { label: "E", kind: "total" }],
    stepColors: { increase: UP, decrease: DOWN },
  };
  const f = fills(s);
  assert.equal(f.c1s0, UP);
  assert.equal(f.c1s1, DOWN);
});

test("with stepColors the legend names Increase and Decrease", () => {
  const s = { ...STATE, showLegend: true, stepColors: { increase: UP, decrease: DOWN } };
  const shown = texts(waterfallScene(s)).map((t) => t.lines.join(" "));
  for (const t of ["Increase", "Decrease", "Sales", "Subtotal / Total"]) assert.ok(shown.includes(t), t);
  assert.ok(validateChartSpec({ kind: "waterfall", state: s }).ok);
});
