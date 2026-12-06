import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_TICK_MATRIX, DEFAULT_TRENDS_TABLE, type TableState } from "../src/core/components/table.ts";
import { detectRange, freshWorkbook, workbookToState } from "../src/sheet/datasheet.ts";

const roundTrip = (s: TableState) => {
  const wb = freshWorkbook("reducto.table", s);
  const res = workbookToState("reducto.table", wb, detectRange(wb), s);
  assert.deepEqual(res.problems, []);
  return res.state as TableState;
};

test("a rating cell that is not one of the five is flagged", () => {
  const s = { ...DEFAULT_TRENDS_TABLE, rows: [["Prices", "a", "b", "upwards"]] };
  const wb = freshWorkbook("reducto.table", s);
  const res = workbookToState("reducto.table", wb, detectRange(wb), s);
  assert.match(res.problems[0]?.text ?? "", /a rating is negative/);
});

for (const [name, s] of [["trends table", DEFAULT_TRENDS_TABLE], ["tick matrix", DEFAULT_TICK_MATRIX]] as const)
  test(`the ${name} comes back from its datasheet unchanged`, () => {
    const back = roundTrip(s);
    assert.deepEqual(back.columns, s.columns);
    assert.deepEqual(back.rows, s.rows.map((r) => r.map((v) => (v === false ? false : v))));
  });
