import assert from "node:assert/strict";
import { test } from "node:test";
import { validateChartSpec } from "../src/core/validate.ts";
import { DEFAULT_TICK_MATRIX, DEFAULT_TRENDS_TABLE } from "../src/core/components/table.ts";
import { DEFAULT_VALUE_CHAIN } from "../src/core/components/process-flow.ts";

const errors = (spec: any) => {
  const r = validateChartSpec(spec);
  return r.ok ? [] : r.errors;
};

test("the three pattern samples validate", () => {
  assert.deepEqual(errors({ kind: "table", state: DEFAULT_TRENDS_TABLE }), []);
  assert.deepEqual(errors({ kind: "table", state: DEFAULT_TICK_MATRIX }), []);
  assert.deepEqual(errors({ kind: "processFlow", state: DEFAULT_VALUE_CHAIN }), []);
});

test("a table group end names an existing column header", () => {
  const state = { ...DEFAULT_TICK_MATRIX, groups: [{ label: "X", from: "Nope", to: DEFAULT_TICK_MATRIX.columns[2]!.header }] };
  const e = errors({ kind: "table", state });
  assert.equal(e.length, 1);
  assert.match(e[0]!, /table group "X".from "Nope" is not one of/);
});

test("a rating outside the five gets a Did you mean", () => {
  const rows = DEFAULT_TRENDS_TABLE.rows.map((r, i) => (i === 0 ? [...r.slice(0, 3), "postive"] : r));
  const e = errors({ kind: "table", state: { ...DEFAULT_TRENDS_TABLE, rows } });
  assert.equal(e.length, 1);
  assert.match(e[0]!, /Did you mean "positive"\?/);
});

test("a process flow row group end names an existing row title", () => {
  const state = { ...DEFAULT_VALUE_CHAIN, rowGroups: [{ label: "G", from: DEFAULT_VALUE_CHAIN.rows[0]!.title, to: "Missing" }] };
  const e = errors({ kind: "processFlow", state });
  assert.equal(e.length, 1);
  assert.match(e[0]!, /rowGroup "G".to "Missing"/);
});
