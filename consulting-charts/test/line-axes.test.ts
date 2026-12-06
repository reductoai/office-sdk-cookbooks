import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { renderStackedColumn } from "../src/core/components/column/index.ts";
import { DEFAULT_COMBO_CHART, DEFAULT_FOOTBALL_FIELD, DEFAULT_CLUSTERED_COLUMN } from "../src/core/components/column-state.ts";

const walk = (xs: any[]): any[] => xs.flatMap((x) => (x.type === "Group" ? walk(x.group.shapes.items) : [x]));
async function textsOf(state: object): Promise<string[]> {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderStackedColumn(slide, state as never);
  return walk(slide.shapes.items).map((s) => s.textFrame?.textRange?.text ?? "");
}

test("a line chart with every series on the secondary axis draws", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderStackedColumn(slide, {
    widthPt: 320,
    heightPt: 240,
    fontSize: 12,
    decimals: 0,
    cagrArrows: [],
    diffArrows: [],
    series: [
      { name: "A", color: "#0E2841", type: "line", axis: "secondary" },
      { name: "B", color: "#156082", type: "line", axis: "secondary" },
    ],
    columns: [
      { label: "2024", values: [3, 5] },
      { label: "2025", values: [4, 9] },
    ],
  } as never);
  const chart = slide.shapes.items.find((s) => s.type === "Chart");
  assert.ok(chart, "the native chart is on the slide");
});

test("a 100% area's line keeps its own unit on the secondary axis", async () => {
  const texts = await textsOf({ ...DEFAULT_COMBO_CHART, layout: "100%", area: true });
  // The margin runs 38% to 48%: its axis reads 0% to 50%, the area's 0% to 100%.
  assert.ok(texts.includes("50%") && texts.includes("100%"), texts.join());
  assert.ok(!texts.some((t) => /^\d{4,}%$/.test(t)), texts.join());
});

test("100% without bars or areas leaves lines in their own unit, with no share axis", async () => {
  const ff = await textsOf({ ...DEFAULT_FOOTBALL_FIELD, layout: "100%" });
  assert.ok(ff.includes("€61") && !ff.some((t) => t.endsWith("%")), ff.join());
  const lines = DEFAULT_CLUSTERED_COLUMN.series.map((s) => ({ ...s, type: "line" as const }));
  const area = await textsOf({ ...DEFAULT_CLUSTERED_COLUMN, series: lines, layout: "100%", area: true });
  assert.ok(!area.includes("100%"), area.join());
});

test("an axis that leaves zero out keeps its baseline on the plot's edge", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderStackedColumn(slide, DEFAULT_FOOTBALL_FIELD);
  for (const s of walk(slide.shapes.items))
    assert.ok(s.left >= 0 && s.left + s.width <= DEFAULT_FOOTBALL_FIELD.widthPt, `${s.name} at ${s.left}`);
});

test("a CAGR reads the same on columns and on an area", async () => {
  const cagr = [{ from: "2021", to: "2023" }];
  const base = { ...DEFAULT_CLUSTERED_COLUMN, layout: "stacked", cagrArrows: cagr };
  const pills = (ts: string[]) => ts.filter((t) => t.endsWith("p.a."));
  const col = pills(await textsOf(base));
  const area = pills(await textsOf({ ...base, area: true }));
  assert.equal(col.length, 1);
  assert.deepEqual(area, col);
});
