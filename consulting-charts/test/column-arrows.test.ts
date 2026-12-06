import assert from "node:assert/strict";
import { test } from "node:test";
import { columnScene } from "../src/core/components/column/scene.ts";
import { DEFAULT_CLUSTERED_COLUMN, DEFAULT_STACKED_COLUMN } from "../src/core/components/column-state.ts";
import { clipSegment } from "../src/core/chart/geom.ts";
import { flatten, texts } from "../src/core/chart/scene.ts";

// Steep growth: the CAGR line climbs across the difference arrow over the last two columns.
const steep = (values: number[]) =>
  columnScene({
    ...DEFAULT_STACKED_COLUMN,
    series: DEFAULT_STACKED_COLUMN.series.slice(0, 1),
    columns: values.map((v, i) => ({ label: String(2019 + i), values: [v] })),
  });

test("no arrow line crosses another arrow's pill or any caption", () => {
  for (const values of [[9.5, 14.5, 2.5, 0.8, 2.7, 115.9], [7, 12, 4, 142, 15, 127], [1, 2, 4, 8, 16, 32]]) {
    const scene = steep(values);
    const arrows = flatten(scene.marks).filter((m) => m.kind === "line" && m.role === "arrow");
    const pills = texts(scene).filter((t) => t.role === "pill-label" || t.role === "pill-caption");
    assert.equal(pills.length, 4);
    for (const a of arrows)
      for (const t of pills.filter((t) => t.role === "pill-caption" || t.key !== a.key)) assert.equal(a.kind === "line" && clipSegment(a.seg, t.box), null, `arrow crosses "${t.lines.join(" ")}" (${values})`);
  }
});


test("an arrow cut under its caption keeps one arrowhead, at its end", () => {
  // In a half-slide slot the clustered chart's CAGR line runs through its own caption and is cut there.
  const half = { ...DEFAULT_CLUSTERED_COLUMN, widthPt: 420 };
  for (const state of [DEFAULT_STACKED_COLUMN, DEFAULT_CLUSTERED_COLUMN, half]) {
    const lines = flatten(columnScene(state).marks).filter((m) => m.kind === "line" && m.role === "arrow");
    const heads = Map.groupBy(lines.filter((m) => m.kind === "line" && m.stroke.arrow), (m) => m.key);
    assert.ok(heads.size > 0);
    if (state === half) assert.ok(lines.length > heads.size, "the half-width arrow is cut");
    for (const [key, of] of heads) assert.equal(of.length, 1, `arrow ${key} has ${of.length} arrowheads`);
  }
});
