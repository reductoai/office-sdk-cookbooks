import assert from "node:assert/strict";
import { test } from "node:test";
import { numericCategories } from "../src/core/components/stacked-column.ts";

const cols = (...labels: string[]) => labels.map((label) => ({ label }));

test("a line chart over years spaces them by value, as think-cell's scatter does", () => {
  assert.deepEqual(
    numericCategories({ bar: false, order: [], columns: cols("2020", "2022", "2030") }),
    [2020, 2022, 2030],
  );
});

test("text, unordered or column categories stay evenly spaced", () => {
  assert.equal(numericCategories({ bar: false, order: [], columns: cols("2020", "FY22") }), null);
  assert.equal(numericCategories({ bar: false, order: [], columns: cols("2022", "2020") }), null);
  assert.equal(numericCategories({ bar: false, order: [0], columns: cols("2020", "2022") }), null);
});
