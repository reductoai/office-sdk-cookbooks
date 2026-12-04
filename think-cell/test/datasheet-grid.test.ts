import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_MEKKO, type MekkoState } from "../src/core/components/mekko.ts";
import { DEFAULT_PIE, type PieState } from "../src/core/components/pie.ts";
import {
  DEFAULT_STACKED_COLUMN,
  type StackedColumnState,
} from "../src/core/components/stacked-column.ts";
import { DEFAULT_TORNADO, type TornadoState } from "../src/core/components/tornado.ts";
import { DEFAULT_WATERFALL, type WaterfallState } from "../src/core/components/waterfall.ts";
import {
  type AnyChartState,
  type ChartKind,
  gridLayout,
  loadWorkbook,
  relayoutGrid,
  workbookToState,
} from "../src/editor/datasheet.ts";

const read = <T>(kind: ChartKind, s: { workbook: never; range: never }, prev: AnyChartState) => {
  const res = workbookToState(kind, s.workbook, s.range, prev);
  assert.deepEqual(res.problems, []);
  return res.state as T;
};

const column: StackedColumnState = {
  ...DEFAULT_STACKED_COLUMN,
  series: DEFAULT_STACKED_COLUMN.series.slice(0, 3),
  columns: [
    { label: "2023", values: [3.5, 5.1, 14.9] },
    { label: "2024", values: [5.3, 3.9, 21.8] },
  ],
};

test("Transpose runs categories down column A and series across, bottom segment first, as think-cell does", async () => {
  const seeded = await loadWorkbook("reducto.stackedColumn", column);
  const sheet = seeded.workbook.sheet(0);
  assert.equal(sheet.value(1, 0), column.series[2]!.name);
  const t = relayoutGrid(seeded.workbook, seeded.range, { transpose: true });
  const ts = t.workbook.sheet(0);
  assert.equal(String(ts.value(1, 0)), "2023");
  assert.equal(ts.value(0, 1), column.series[0]!.name);
  assert.equal(ts.value(0, 3), column.series[2]!.name);
  assert.equal(ts.value(2, 3), 21.8);
  assert.deepEqual(t.range, { ...seeded.range, r2: 2, c2: 3 });
  assert.equal(gridLayout(t.workbook, t.range).transposed, true);
  const state = read<StackedColumnState>("reducto.stackedColumn", t as never, column);
  assert.deepEqual(state.columns, column.columns);
  assert.equal(state.transposed, true);
  const back = relayoutGrid(t.workbook, t.range, { transpose: true });
  assert.deepEqual(back.range, seeded.range);
  assert.equal(back.workbook.sheet(0).value(1, 0), column.series[2]!.name);
});

test("a transposed sheet keeps its 100%= cells and formulas as a column", async () => {
  const seeded = await loadWorkbook("reducto.stackedColumn", { ...column, baseRow: true });
  seeded.workbook.sheet(0).setValue(1, 1, 50);
  const t = relayoutGrid(seeded.workbook, seeded.range, { transpose: true });
  assert.deepEqual(gridLayout(t.workbook, t.range), { transposed: true, lines: ["base"] });
  assert.equal(t.workbook.sheet(0).value(1, 1), 50);
  const state = read<StackedColumnState>("reducto.stackedColumn", t as never, column);
  assert.equal(state.columns[0]!.hundred, 50);
  assert.equal(state.baseRow, true);
});

test("a fresh sheet comes back transposed when the chart was", async () => {
  const seeded = await loadWorkbook("reducto.stackedColumn", { ...column, transposed: true });
  assert.equal(gridLayout(seeded.workbook, seeded.range).transposed, true);
  const state = read<StackedColumnState>("reducto.stackedColumn", seeded as never, column);
  assert.deepEqual(state.columns, column.columns);
});

test("a bar chart's sheet runs categories down column A, as think-cell's bar charts do", async () => {
  const bar: StackedColumnState = { ...column, orientation: "bar" };
  const seeded = await loadWorkbook("reducto.stackedColumn", bar);
  assert.equal(String(seeded.workbook.sheet(0).value(1, 0)), "2023");
  assert.equal(seeded.workbook.sheet(0).value(0, 1), column.series[0]!.name);
  const state = read<StackedColumnState>("reducto.stackedColumn", seeded as never, bar);
  assert.deepEqual(state.columns, column.columns);
  assert.equal(state.transposed, undefined);
});

test("a waterfall's restart survives renaming its bar in the sheet", async () => {
  const prev: WaterfallState = {
    ...DEFAULT_WATERFALL,
    series: DEFAULT_WATERFALL.series.slice(0, 1),
    columns: [
      { label: "A", kind: "step", values: [10] },
      { label: "B", kind: "step", values: [5], restart: true },
      { label: "Sum", kind: "total" },
    ],
  };
  const seeded = await loadWorkbook("reducto.waterfall", prev);
  seeded.workbook.sheet(0).setValue(0, 2, "Bridge");
  const state = read<WaterfallState>("reducto.waterfall", seeded as never, prev);
  assert.deepEqual(state.columns[1], { label: "Bridge", kind: "step", values: [5], restart: true });
});

test("a waterfall's 100%= row sets each bar's 100% value", async () => {
  const seeded = await loadWorkbook("reducto.waterfall", DEFAULT_WATERFALL);
  const on = relayoutGrid(seeded.workbook, seeded.range, { line: "base" });
  on.workbook.sheet(0).setValue(1, 3, 40);
  const state = read<WaterfallState>("reducto.waterfall", on as never, DEFAULT_WATERFALL);
  assert.deepEqual(state.columns[2], { label: "Revenue", kind: "total", hundred: 40 });
  assert.equal(state.baseRow, true);
});

test("a Marimekko's Width row sets column widths apart from the totals", async () => {
  const prev: MekkoState = { ...DEFAULT_MEKKO, axis: "unit" };
  prev.columns = prev.columns.map((c, i) => ({ ...c, width: i + 1 }));
  const seeded = await loadWorkbook("reducto.mekko", prev);
  assert.deepEqual(gridLayout(seeded.workbook, seeded.range).lines, ["width"]);
  const state = read<MekkoState>("reducto.mekko", seeded as never, prev);
  assert.deepEqual(
    state.columns.map((c) => c.width),
    prev.columns.map((_, i) => i + 1),
  );
  assert.equal(state.widthRow, true);
});

test("a tornado's sheet is think-cell's bar grid: factors down column A, left and right series across", async () => {
  const seeded = await loadWorkbook("reducto.tornado", DEFAULT_TORNADO);
  const sheet = seeded.workbook.sheet(0);
  assert.equal(sheet.value(0, 1), DEFAULT_TORNADO.leftSeries.name);
  assert.equal(sheet.value(0, 2), DEFAULT_TORNADO.rightSeries.name);
  assert.equal(sheet.value(1, 0), DEFAULT_TORNADO.rows[0]!.label);
  const state = read<TornadoState>("reducto.tornado", seeded as never, DEFAULT_TORNADO);
  assert.deepEqual(state.rows, DEFAULT_TORNADO.rows);
  assert.equal(state.transposed, undefined);
});

test("a pie's sheet is a one-category grid with one slice per row, in sheet order", async () => {
  const seeded = await loadWorkbook("reducto.pie", DEFAULT_PIE);
  const sheet = seeded.workbook.sheet(0);
  assert.equal(sheet.value(1, 0), DEFAULT_PIE.slices[0]!.label);
  assert.equal(sheet.value(1, 1), DEFAULT_PIE.slices[0]!.value);
  const state = read<PieState>("reducto.pie", seeded as never, DEFAULT_PIE);
  assert.deepEqual(state.slices, DEFAULT_PIE.slices);
});
