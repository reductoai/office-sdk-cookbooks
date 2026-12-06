// Defects found by driving the studio: each pane change the editor makes, as a state, gives a sound chart.
import assert from "node:assert/strict";
import test from "node:test";
import { DEFAULT_STACKED_COLUMN, type StackedColumnState } from "../src/core/components/index.ts";
import { familyScene } from "../src/core/components/column/index.ts";
import { texts } from "../src/core/chart/scene.ts";

const ORDERS = ["sheet", "reverse", "descending", "ascending"] as const;
// The CAGR pill: the column family labels it "pill-label", the area "label" (its caption is the other label).
const cagr = (s: StackedColumnState) =>
  texts(familyScene(s)).find((t) => (t.role === "pill-label" || t.role === "label") && t.lines.join(" ").includes("%"))?.lines.join(" ");

test("a CAGR reads from its start to its end whatever the category order", () => {
  for (const area of [false, true]) {
    const base = { ...DEFAULT_STACKED_COLUMN, area: area || undefined };
    const want = cagr(base);
    assert.ok(want);
    for (const categoryOrder of ORDERS) assert.equal(cagr({ ...base, categoryOrder }), want, `${categoryOrder} area=${area}`);
  }
});

test("a stacked area's value axis starts at zero, sorted or not", () => {
  for (const categoryOrder of ORDERS) {
    const sc = familyScene({ ...DEFAULT_STACKED_COLUMN, area: true, showTotals: false, segmentLabels: "none", categoryOrder });
    const native = sc.marks.find((m) => m.kind === "native");
    assert.ok(native?.kind === "native" && native.chart.type === "lines");
    assert.equal((native.chart.options as { primary: number[] }).primary[0], 0, categoryOrder);
  }
});
