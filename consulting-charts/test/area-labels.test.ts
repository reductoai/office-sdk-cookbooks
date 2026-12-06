import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  renderStackedColumn,
  type StackedColumnState,
  familyScene,
} from "../src/core/components/column/index.ts";
import { SPACE } from "../src/core/chart/theme.ts";
import { inset, shapeMeetsRect } from "../src/core/chart/geom.ts";
import { shapesOf } from "../src/core/chart/scene.ts";

const AREA: StackedColumnState = {
  widthPt: 300,
  heightPt: 260,
  area: true,
  legendPosition: "series",
  valueAxis: true,
  decimals: 0,
  series: [
    { name: "Series 1", color: "#156082", labels: "all" },
    { name: "Series 2", color: "#E97132" },
  ],
  columns: [
    { label: "2024", values: [4.1, 5.1] },
    { label: "2025", values: [5.3, 2.4] },
    { label: "2026", values: [3.2, 2] },
  ],
  cagrArrows: [],
  diffArrows: [],
};

async function draw(state: StackedColumnState) {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderStackedColumn(slide, state);
  return slide.shapes.items.map((s) => ({
    text: s.textFrame?.textRange.text ?? "",
    color: s.textFrame?.textRange.font.color,
    shape: s,
  }));
}

test("Add Labels on one area series labels its points only, in white on the fill", async () => {
  const shapes = await draw(AREA);
  for (const v of ["4", "5", "3"]) {
    const label = shapes.find((s) => s.text === v && s.color === "#FFFFFF");
    assert.ok(label, `no label ${v}`);
  }
});

test("an area label dragged off its band turns black and keeps a leader", async () => {
  const shapes = await draw({
    ...AREA,
    labels: [{ series: "Series 1", category: "2025", dx: 25, dy: -68, leader: true }],
  });
  assert.ok(shapes.find((s) => s.text === "5" && s.color === "#000000"));
  assert.ok(shapes.some((s) => s.shape.name === "cc-leader"));
});

test("a 100% area category with a 100%= of 100 reads its values as percentage points", async () => {
  const shapes = await draw({
    ...AREA,
    layout: "100%",
    columns: AREA.columns.map((c, i) => (i === 0 ? { ...c, hundred: 100 } : c)),
  });
  assert.ok(
    shapes.some((s) => s.text === "100%"),
    "percent axis",
  );
  assert.ok(
    shapes.some((s) => s.text === "4%"),
    shapes.map((s) => s.text).join("|"),
  );
});

const SPIKY: StackedColumnState = {
  ...AREA,
  widthPt: 420,
  showTotals: true,
  segmentLabels: "value",
  series: [
    { name: "A", color: "#156082" },
    { name: "B", color: "#E97132" },
    { name: "C", color: "#7DB3D8" },
  ],
  decimals: 1,
  columns: [5, 90, 4, 80, 6, 70].map((v, i) => ({ label: String(2020 + i), values: [v, 0.2, i % 2 ? v / 2 : 1] })),
};

test("area totals and values outside their band stay within a short leader of their point", () => {
  const scene = familyScene(SPIKY);
  const fs = SPIKY.fontSize ?? 14;
  for (const m of scene.marks)
    if (m.kind === "line" && m.role === "leader")
      assert.ok(Math.hypot(m.seg[1].x - m.seg[0].x, m.seg[1].y - m.seg[0].y) <= SPACE.reach * fs + 1e-6);
});

test("no area label covers a foreign band, and a value its band can never hold is not asked for", () => {
  const scene = familyScene(SPIKY);
  const bands = scene.marks.flatMap((m) => (m.kind === "native" ? m.drawn : [])).filter((m) => m.role === "area");
  const texts = scene.marks.filter((m) => m.kind === "text" && m.role === "segment-label");
  assert.ok(texts.length > 0 && bands.length === 3);
  for (const t of texts)
    for (const b of bands)
      if (t.kind === "text" && b.key !== t.key) assert.ok(!shapesOf(b).some((sh) => shapeMeetsRect(sh, inset(t.box, 0.5))));
  // B is a sliver between two bands: its values are neither placed nor dropped.
  assert.ok(!scene.dropped.some((d) => d.text === "0.2"));
  assert.ok(!texts.some((t) => t.kind === "text" && t.lines.join("") === "0.2"));
});
