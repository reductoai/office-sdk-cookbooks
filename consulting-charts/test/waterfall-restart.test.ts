import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_WATERFALL, type WaterfallState } from "../src/core/components/waterfall.ts";
import { loadWorkbook } from "../src/editor/datasheet.ts";
import { workbookToState } from "../src/sheet/datasheet.ts";

test("a bar keeps its new summation (a deleted connector) across a datasheet edit", async () => {
  const prev: WaterfallState = {
    ...DEFAULT_WATERFALL,
    series: DEFAULT_WATERFALL.series.slice(0, 1),
    columns: [
      { label: "A", kind: "step", values: [10] },
      { label: "B", kind: "step", values: [5], restart: true },
      { label: "Sum", kind: "total" },
    ],
  };
  const { workbook, range } = await loadWorkbook("reducto.waterfall", prev);
  const res = workbookToState("reducto.waterfall", workbook, range, prev);
  assert.deepEqual(res.problems, []);
  const cols = (res.state as WaterfallState).columns;
  assert.deepEqual(cols[1], { label: "B", kind: "step", values: [5], restart: true });
  const sheet = workbook.sheet(range.sheet);
  assert.equal(sheet.value(1, 2), 5);
});
