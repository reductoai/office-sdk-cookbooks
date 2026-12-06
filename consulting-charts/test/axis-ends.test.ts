import assert from "node:assert/strict";
import { test } from "node:test";
import { texts } from "../src/core/chart/scene.ts";
import { bubbleScene, DEFAULT_SCATTER, type BubbleMatrixState } from "../src/core/components/bubble.ts";
import { DEFAULT_COMBO_CHART, DEFAULT_LINE_CHART, type StackedColumnState } from "../src/core/components/column-state.ts";
import { columnScene, fitScaleToData } from "../src/core/components/column/index.ts";
import { validateChartSpec } from "../src/core/validate.ts";

const shown = (s: { marks: unknown }) => texts(s as never).map((t) => t.lines.join(" "));
const pct = (s: StackedColumnState) => shown(columnScene(s)).filter((t) => /^\d+%$/.test(t)).map((t) => Number(t.slice(0, -1)));

const SCATTER: BubbleMatrixState = {
  ...DEFAULT_SCATTER,
  xPrefix: "",
  xSuffix: "",
  points: [
    { label: "A", x: 7, y: 10, group: "Premium players", size: 1 },
    { label: "B", x: 9.5, y: 14, group: "Premium players", size: 1 },
    { label: "C", x: 12, y: 18, group: "Premium players", size: 1 },
  ],
};

test("a scatter's xMin and xMax set the x-axis ends", () => {
  const ticks = (s: BubbleMatrixState) => shown(bubbleScene(s)).filter((t) => /^\d+$/.test(t)).map(Number);
  assert.ok(Math.min(...ticks(SCATTER)) < 6, "automatic: the axis starts near zero");
  const fixed = ticks({ ...SCATTER, xMin: 6, xMax: 13 });
  assert.ok(Math.min(...fixed) >= 6 && Math.max(...fixed) === 13, String(fixed));
  const v = validateChartSpec({ kind: "bubble", state: { ...SCATTER, xMin: 13, xMax: 6 } });
  assert.ok(!v.ok && v.errors.some((e) => e.includes("xMin must be below xMax")));
});

test("a combination chart's secondary axis takes a minimum and a maximum", () => {
  const auto = pct(DEFAULT_COMBO_CHART);
  assert.ok(Math.max(...auto) < 60);
  const fixed = pct({ ...DEFAULT_COMBO_CHART, secondaryAxisMin: 20, secondaryAxisMax: 60 });
  assert.equal(Math.min(...fixed), 20);
  assert.equal(Math.max(...fixed), 60);
  // As axisMax, the maximum is a floor on the axis end: data above it still fits.
  const low = pct({ ...DEFAULT_COMBO_CHART, secondaryAxisMax: 30 });
  assert.ok(Math.max(...low) >= 48, String(low));
  assert.deepEqual(pct(fitScaleToData({ ...DEFAULT_COMBO_CHART, secondaryAxisMin: 20, secondaryAxisMax: 60 })), auto, "Fit Scale to Data drops them");
  const v = validateChartSpec({ kind: "stackedColumn", state: { ...DEFAULT_COMBO_CHART, secondaryAxisMin: 60, secondaryAxisMax: 20 } });
  assert.ok(!v.ok && v.errors.some((e) => e.includes("secondaryAxisMin must be below secondaryAxisMax")));
});

test("a line chart's secondary axis takes the same ends", () => {
  const s: StackedColumnState = {
    ...DEFAULT_LINE_CHART,
    secondaryUnit: { suffix: "%" },
    series: [DEFAULT_LINE_CHART.series[0]!, { ...DEFAULT_LINE_CHART.series[1]!, axis: "secondary" }],
  };
  const fixed = pct({ ...s, secondaryAxisMin: 0, secondaryAxisMax: 500 });
  assert.equal(Math.min(...fixed), 0);
  assert.equal(Math.max(...fixed), 500);
});
