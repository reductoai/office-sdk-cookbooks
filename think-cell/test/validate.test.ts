import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { ThinkCellDeck, validateChartSpec, type ThinkCellChartSpec } from "../src/core/index.ts";
import { DEFAULT_STACKED_COLUMN } from "../src/core/components/column-state.ts";

const errorsOf = (spec: unknown) => {
  const res = validateChartSpec(spec as ThinkCellChartSpec);
  return res.ok ? [] : res.errors;
};
const column = (state: object) => ({
  kind: "stackedColumn",
  state: {
    series: [{ name: "A", color: "" }],
    columns: [
      { label: "2023", values: [1] },
      { label: "2024", values: [2] },
    ],
    ...state,
  },
});

test("a valid spec passes with no warnings", () => {
  assert.deepEqual(validateChartSpec(column({}) as ThinkCellChartSpec), { ok: true, warnings: [] });
});

test("an unknown field names the closest real one", () => {
  assert.deepEqual(errorsOf(column({ segmentLabel: "value" })), [
    'stackedColumn has no field "segmentLabel". Did you mean "segmentLabels"?',
  ]);
  const [err] = errorsOf(
    column({ series: [{ name: "A", color: "", labels: "all", markr: "circle" }] }),
  );
  assert.match(err!, /series "A" has no field "markr". Did you mean "marker"\?/);
});

test("an enum value outside its list names the allowed values", () => {
  assert.deepEqual(errorsOf(column({ layout: "stack" })), [
    'stackedColumn layout is "stack"; use one of "stacked", "100%", "clustered". Did you mean "stacked"?',
  ]);
  assert.match(
    errorsOf({
      kind: "tornado",
      state: { mode: "delta", rows: [{ label: "x", left: -1, right: 1 }] },
    })[0]!,
    /tornado mode is "delta"; use one of "tornado", "butterfly"/,
  );
  assert.match(
    errorsOf({
      kind: "pie",
      state: { slices: [{ label: "a", value: 1 }], labelContent: "percentage" },
    })[0]!,
    /pie labelContent/,
  );
});

test("arrows must name categories and series that exist", () => {
  const errs = errorsOf(column({ cagrArrows: [{ from: "2019", to: "2024", series: "B" }] }));
  assert.match(errs[0]!, /cagrArrows\[0\]\.from "2019" is not one of "2023", "2024"/);
  assert.match(errs[1]!, /cagrArrows\[0\]\.series "B" is not one of "A"/);
  assert.match(errs.at(-1)!, /spread DEFAULT_\* sample/);
});

test("a spread sample's own arrows fail on new categories", () => {
  const errs = errorsOf({
    kind: "stackedColumn",
    state: {
      ...DEFAULT_STACKED_COLUMN,
      ...column({}).state,
      columns: [{ label: "FY25", values: [1] }],
    },
  });
  assert.ok(errs.some((e) => e.includes("diffArrows[0].from")));
});

test("each column needs one finite value per series", () => {
  const errs = errorsOf(
    column({
      columns: [
        { label: "2023", values: [1, 2] },
        { label: "2024", values: [Number.NaN] },
      ],
    }),
  );
  assert.deepEqual(errs, [
    'stackedColumn column "2023" has 2 values for 1 series.',
    'stackedColumn column "2024" value 1 must be a finite number, not null.',
  ]);
});

test("an unknown chart kind lists the kinds", () => {
  assert.match(
    errorsOf({ kind: "stackedColumns", state: {} })[0]!,
    /Unknown chart kind "stackedColumns".*Did you mean "stackedColumn"\?/,
  );
});

test("bubble points name a listed group, and log axes need positive values", () => {
  const errs = errorsOf({
    kind: "bubble",
    state: {
      xLog: true,
      groups: [{ name: "Peers", color: "" }],
      points: [{ label: "P", x: 0, y: 1, size: 1, group: "Peer" }],
    },
  });
  assert.deepEqual(errs, [
    'bubble point "P" needs x > 0 on a log axis.',
    'bubble point "P" group "Peer" is not one of "Peers". Did you mean "Peers"?',
  ]);
});

test("gantt dates are checked and a today outside the range warns", () => {
  const res = validateChartSpec({
    kind: "gantt",
    state: {
      rangeStart: "2025-01-01",
      rangeEnd: "2025-12-31",
      today: "2026-03-01",
      rows: [{ workstream: "W", task: "T", kind: "bar", start: "2025-05-01", end: "2025-04-01" }],
    },
  });
  assert.equal(res.ok, false);
  assert.deepEqual(!res.ok && res.errors, ['gantt row "T" ends before it starts.']);
  assert.match(res.warnings[0]!, /today "2026-03-01" is outside the range/);
});

test("the deck API throws every error at once", async () => {
  const deck = await ThinkCellDeck.create();
  const slide = deck.addSlide({ title: "t" });
  await assert.rejects(
    slide.addStackedColumn({ ...column({}).state, layout: "stack", legendPos: "top" } as never),
    /Invalid stackedColumn chart spec:\n- stackedColumn has no field "legendPos"[^\n]*\n- stackedColumn layout/,
  );
});

test("bubble groups default to the groups the points name", async () => {
  const deck = await ThinkCellDeck.create();
  const slide = deck.addSlide({ title: "t" });
  await slide.addBubbleMatrix({
    points: [
      { label: "a", x: 1, y: 1, size: 1, group: "North" },
      { label: "b", x: 2, y: 2, size: 1, group: "South" },
    ],
  });
  assert.ok(
    validateChartSpec({
      kind: "bubble",
      state: { points: [{ label: "a", x: 1, y: 1, size: 1, group: "North" }] },
    }).ok,
  );
});
