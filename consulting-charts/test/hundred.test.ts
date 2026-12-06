import assert from "node:assert/strict";
import { test } from "node:test";
import {
  DEFAULT_STACKED_COLUMN,
  type StackedColumnState,
} from "../src/core/components/column/index.ts";
import { loadWorkbook } from "../src/editor/datasheet.ts";
import { gridLayout, relayoutGrid, workbookToState } from "../src/sheet/datasheet.ts";

const prev: StackedColumnState = {
  ...DEFAULT_STACKED_COLUMN,
  layout: "100%",
  series: DEFAULT_STACKED_COLUMN.series.slice(0, 2),
  columns: [
    { label: "A", values: [1, 1] },
    { label: "B", values: [1, 1] },
  ],
};

test("a 100%= cell scales a category's % cells to absolute values", async () => {
  const { workbook, range } = await loadWorkbook("reducto.stackedColumn", {
    ...prev,
    baseRow: true,
  });
  const sheet = workbook.sheet(range.sheet);
  assert.deepEqual(gridLayout(workbook, range).lines, ["base"]);
  sheet.setValue(1, 1, 200);
  sheet.setValue(3, 1, "30%");
  sheet.setValue(2, 1, "70%");
  const res = workbookToState("reducto.stackedColumn", workbook, range, prev);
  assert.deepEqual(res.problems, []);
  const state = res.state as StackedColumnState;
  assert.deepEqual(state.columns[0], { label: "A", values: [60, 140], hundred: 200 });
  assert.deepEqual(state.columns[1], { label: "B", values: [1, 1] });
  assert.equal(state.baseRow, true);
  assert.equal(state.series.length, 2);
});

test("Edit Data Layout adds the 100%= row under the categories and takes it out again", async () => {
  const seeded = await loadWorkbook("reducto.stackedColumn", prev);
  const on = relayoutGrid(seeded.workbook, seeded.range, { line: "base" });
  assert.deepEqual(gridLayout(on.workbook, on.range).lines, ["base"]);
  assert.equal(on.range.r2, seeded.range.r2 + 1);
  const res = workbookToState("reducto.stackedColumn", on.workbook, on.range, prev);
  assert.deepEqual((res.state as StackedColumnState).columns, prev.columns);
  const off = relayoutGrid(on.workbook, on.range, { line: "base" });
  assert.deepEqual(gridLayout(off.workbook, off.range).lines, []);
  assert.equal(off.range.r2, seeded.range.r2);
});
