import assert from "node:assert/strict";
import { test } from "node:test";
import { texts } from "../src/core/chart/scene.ts";
import { DEFAULT_STACKED_COLUMN, columnScene } from "../src/core/components/column/index.ts";
import { DEFAULT_WATERFALL, waterfallScene } from "../src/core/components/waterfall.ts";
import { cagrSpan, periodOf } from "../src/core/components/shared.ts";

const QUARTERS = ["Q1-24", "Q2-24", "Q3-24", "Q4-24", "Q1-25", "Q2-25", "Q3-25", "Q4-25"];
const REVENUE = [82, 88, 91, 97, 104, 109, 118, 126];
const quarterly = (labels = QUARTERS, arrow: object = {}) => ({
  ...DEFAULT_STACKED_COLUMN,
  series: [{ name: "Revenue", color: "#1E3A5F" }],
  columns: labels.map((label, i) => ({ label, values: [REVENUE[i]!] })),
  cagrArrows: [{ from: labels[0]!, to: labels.at(-1)!, ...arrow }],
  diffArrows: [],
});
const pill = (ts: string[]) => ts.filter((t) => /p\.a\.|per period/.test(t));
const textOf = (m: { marks: unknown }) => texts(m as never).map((t) => t.lines.join(" "));

test("periods in the usual spellings are recognised; other labels are not", () => {
  const month = (l: string) => periodOf(l)?.month;
  assert.equal(month("Q1-24"), month("2024"));
  for (const l of ["1Q24", "Q1 2024", "2024Q1", "Q1'24", "Jan-24", "January 2024", "2024-01", "H1 2024", "FY24", "FY2024", "2024E"])
    assert.equal(month(l), 2024 * 12, l);
  assert.equal(month("Q4-25") - month("Q1-24"), 21);
  for (const l of ["A", "B2B", "Revenue", "Market", "24", "Germany"]) assert.equal(periodOf(l), null, l);
  assert.deepEqual(cagrSpan("Q1", "Q4", 3), { periods: 0.75, annual: true });
  assert.deepEqual(cagrSpan("A", "C", 2), { periods: 2, annual: false });
  assert.deepEqual(cagrSpan("A", "C", 2, 5), { periods: 5, annual: true });
});

test("a CAGR arrow over quarters gives the annual rate", () => {
  // (126/82)^(12/21) - 1 = 27.8%
  assert.deepEqual(pill(textOf(columnScene(quarterly() as never))), ["+28% p.a."]);
  assert.deepEqual(pill(textOf(columnScene({ ...quarterly(), area: true } as never))), ["+28% p.a."]);
});

test("a CAGR arrow over labels that are no periods does not claim p.a.", () => {
  const labels = ["A", "B", "C", "D", "E", "F", "G", "H"];
  assert.deepEqual(pill(textOf(columnScene(quarterly(labels) as never))), ["+6% per period"]);
  assert.deepEqual(pill(textOf(columnScene({ ...quarterly(labels), area: true } as never))), ["+6% per period"]);
});

test("a CAGR arrow's years, when given, set its span", () => {
  const labels = ["A", "B", "C", "D", "E", "F", "G", "H"];
  // (126/82)^(1/1.75) - 1 = 27.8%
  assert.deepEqual(pill(textOf(columnScene(quarterly(labels, { years: 1.75 }) as never))), ["+28% p.a."]);
});

test("a waterfall CAGR follows the same rule", () => {
  const cols = [
    { label: "2022", kind: "step" as const, values: [100] },
    { label: "Growth", kind: "step" as const, values: [21] },
    { label: "2024", kind: "total" as const },
  ];
  const base = { ...DEFAULT_WATERFALL, series: [DEFAULT_WATERFALL.series[0]!], columns: cols, arrows: [] };
  assert.deepEqual(pill(textOf(waterfallScene({ ...base, cagrArrows: [{ from: "2022", to: "2024" }] }))), ["+10% p.a."]);
  const named = cols.map((c, i) => ({ ...c, label: ["Start", "Growth", "End"][i]! }));
  assert.deepEqual(pill(textOf(waterfallScene({ ...base, columns: named, cagrArrows: [{ from: "Start", to: "End" }] }))), ["+10% per period"]);
  assert.deepEqual(pill(textOf(waterfallScene({ ...base, columns: named, cagrArrows: [{ from: "Start", to: "End", years: 1 }] }))), ["+21% p.a."]);
});
