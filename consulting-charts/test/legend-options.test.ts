import assert from "node:assert/strict";
import { test } from "node:test";
import {
  DEFAULT_AREA_100_CHART,
  DEFAULT_AREA_CHART,
  DEFAULT_CLUSTERED_COLUMN,
  DEFAULT_COMBO_CHART,
  DEFAULT_LINE_CHART,
  DEFAULT_STACKED_BAR,
  DEFAULT_STACKED_COLUMN,
  legendOf,
  type StackedColumnState,
} from "../src/core/components/index.ts";
import { familyScene } from "../src/core/components/column/index.ts";

const charts: Record<string, StackedColumnState> = {
  stacked: DEFAULT_STACKED_COLUMN,
  clustered: DEFAULT_CLUSTERED_COLUMN,
  clusteredBar: { ...DEFAULT_CLUSTERED_COLUMN, orientation: "bar" },
  stackedBar: DEFAULT_STACKED_BAR,
  line: DEFAULT_LINE_CHART,
  combo: DEFAULT_COMBO_CHART,
  area: DEFAULT_AREA_CHART,
  area100: DEFAULT_AREA_100_CHART,
};

test("a chart's legend is one of the places the pane offers it", () => {
  for (const [name, chart] of Object.entries(charts)) {
    const { at, offered } = legendOf(chart);
    assert.ok(offered.includes(at), `${name}: ${at} not in ${offered}`);
    for (const p of [undefined, "top", "bottom", "right", "series", "none"] as const)
      assert.ok(offered.includes(legendOf({ ...chart, legendPosition: p }).at), `${name} asked ${p}`);
  }
});

test("every place offered is the place drawn", () => {
  for (const [name, chart] of Object.entries(charts))
    for (const p of legendOf(chart).offered) assert.equal(legendOf({ ...chart, legendPosition: p }).at, p, name);
});

test("series names stand beyond a value axis on their side instead of being dropped", () => {
  const cases = [
    ["combo, secondary axis", { ...DEFAULT_COMBO_CHART, legendPosition: "series" }],
    ["stacked, axis at the end", { ...DEFAULT_STACKED_COLUMN, valueAxis: true, axisSide: "end", legendPosition: "series" }],
  ] as const;
  for (const [what, state] of cases) {
    const sc = familyScene(state as StackedColumnState);
    const bars = state.series.filter((s) => !s.type || s.type === "column").map((s) => s.name);
    const named = sc.marks.filter((m) => m.kind === "text" && m.role === "series-name").map((m) => (m as { lines: string[] }).lines.join(" "));
    for (const n of bars) assert.ok(named.includes(n), `${what}: ${n} named`);
    const ticks = sc.marks.filter((m) => m.kind === "text" && m.role === "tick-label").map((m) => (m as { box: { left: number; width: number } }).box);
    const names = sc.marks.filter((m) => m.kind === "text" && m.role === "series-name").map((m) => (m as { box: { left: number } }).box);
    const axisRight = Math.max(...ticks.map((b) => b.left + b.width));
    for (const b of names) assert.ok(b.left >= axisRight, `${what}: names right of the axis`);
  }
});
