import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_PROCESS_FLOW, DEFAULT_VALUE_CHAIN, type ProcessFlowState, processFlowFrame, processFlowScene } from "../src/core/components/process-flow.ts";
import { DENSE_CHAIN } from "./support/cases.ts";
import { flatten, shapesOf, texts } from "../src/core/chart/scene.ts";

const scene = (s: ProcessFlowState) => processFlowScene(s);

test("a row group's label stands on end beside its run of rows, with a bracket", () => {
  const sc = scene(DEFAULT_VALUE_CHAIN);
  const labels = texts(sc).filter((t) => t.role === "row-group");
  assert.deepEqual(labels.map((t) => t.lines.join(" ")), ["Core processes", "Support activities"]);
  assert.ok(labels.every((t) => t.rotation === -90));
  const brackets = flatten(sc.marks).filter((m) => m.role === "bracket");
  assert.equal(brackets.length, 2);
  const cells = texts(sc).filter((t) => t.role === "cell");
  const firstCell = Math.min(...cells.map((t) => t.box.left));
  for (const t of labels) {
    const [r] = shapesOf(t);
    assert.ok(r!.kind === "rect" && r.rect.left + r.rect.width <= firstCell, "the label sits left of the rows");
  }
});

test("rows of two row groups stand further apart than rows of one", () => {
  const sc = scene(DEFAULT_VALUE_CHAIN);
  const tops = (ri: number) => flatten(sc.marks).find((m) => m.role === "cell" && m.kind === "rect" && m.key?.startsWith(`cell:${ri}:`));
  const r = (ri: number) => (tops(ri) as any).rect;
  const within = r(1).top - (r(0).top + r(0).height);
  const between = r(3).top - (r(2).top + r(2).height);
  assert.ok(between > within + 1, `${between} vs ${within}`);
});

test("a cell whose text is empty draws no box", () => {
  const sc = scene(DEFAULT_VALUE_CHAIN);
  const keys = flatten(sc.marks).filter((m) => m.role === "cell" && m.kind === "rect").map((m) => m.key);
  assert.ok(!keys.includes("cell:1:5"));
  assert.ok(keys.includes("cell:1:4"));
});

test("the legend shows a square in the accent and its text under the flow", () => {
  const sc = scene(DEFAULT_VALUE_CHAIN);
  const legend = texts(sc).find((t) => t.role === "legend")!;
  assert.equal(legend.lines.join(" "), DEFAULT_VALUE_CHAIN.legend);
  const lowest = Math.max(...flatten(sc.marks).filter((m) => m.role === "cell" && m.kind === "rect").map((m: any) => m.rect.top + m.rect.height));
  assert.ok(legend.box.top >= lowest);
  const swatch = flatten(sc.marks).find((m) => m.role === "legend-swatch");
  assert.ok(swatch && swatch.kind === "marker" && swatch.color === DEFAULT_VALUE_CHAIN.stepColor);
  assert.equal(texts(scene(DEFAULT_PROCESS_FLOW)).filter((t) => t.role === "legend").length, 0);
});

test("the rows of boxes share the height under the steps and fill the frame, text at the top of each box", () => {
  for (const s of [DEFAULT_PROCESS_FLOW, DEFAULT_VALUE_CHAIN]) {
    const state = { ...s, heightPt: 520 };
    const f = processFlowFrame(state);
    const end = f.rowYs.at(-1)! + f.rowHs.at(-1)!;
    assert.ok(Math.abs(end + f.legendH - state.heightPt) < 1e-6, `${end} + ${f.legendH}`);
    const sc = scene(state);
    const rects = flatten(sc.marks).filter((m) => m.role === "cell" && m.kind === "rect");
    for (const t of texts(sc).filter((t) => t.role === "cell")) {
      const r = rects.find((m) => m.key === t.key);
      if (r?.kind !== "rect") continue;
      assert.ok(Math.abs(t.box.top - (r.rect.top + f.pad)) < 1e-6, "top-aligned");
    }
  }
});

test("in a small frame step labels, group labels, cells, row group labels and the legend share one size", () => {
  for (const s of [DEFAULT_VALUE_CHAIN, DENSE_CHAIN])
    for (const [w, h] of [[420, 300], [420, 220], [864, 380]]) {
      const sizes = new Set(texts(scene({ ...s, widthPt: w!, heightPt: h! })).filter((t) => ["group", "step", "cell", "row-group", "legend"].includes(t.role ?? "")).map((t) => t.style.size));
      assert.equal(sizes.size, 1, `${w}x${h}: ${[...sizes]}`);
    }
});

test("process flow cells take inline bold", () => {
  const cell = texts(scene(DEFAULT_VALUE_CHAIN)).find((t) => t.key === "cell:0:0")!;
  assert.ok(cell.runs?.flat().some((r) => r.bold && r.text.includes("seasonal")));
  assert.ok(!cell.lines.join(" ").includes("**"));
});

test("a row group naming a missing row is left out", () => {
  const sc = scene({ ...DEFAULT_VALUE_CHAIN, rowGroups: [{ label: "Ghost", from: "Nope", to: "Plan" }] });
  assert.equal(texts(sc).filter((t) => t.role === "row-group").length, 0);
});
