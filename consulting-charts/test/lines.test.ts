import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_STACKED_COLUMN, columnScene } from "../src/core/components/column/index.ts";

test("a blank line cell is a gap, not a drop to zero", () => {
  const scene = columnScene({
    ...DEFAULT_STACKED_COLUMN,
    cagrArrows: [],
    diffArrows: [],
    series: [{ name: "Bars", color: "#333333" }, { name: "Line", color: "#C00000", type: "line" }],
    columns: [
      { label: "a", values: [5, 1] },
      { label: "b", values: [5, null] },
      { label: "c", values: [5, 3] },
    ],
  });
  const m = scene.marks.find((k) => k.kind === "native");
  const line = m?.kind === "native" && m.chart.type === "bars" ? m.chart.options.lines?.[0] : undefined;
  assert.equal(line?.values[1], null);
});
