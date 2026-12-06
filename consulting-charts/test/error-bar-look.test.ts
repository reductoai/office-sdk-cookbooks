import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { stackedColumnComponent } from "../src/core/components/column/index.ts";
import { DEFAULT_FOOTBALL_FIELD, DEFAULT_STACKED_COLUMN } from "../src/core/components/column-state.ts";
import { cases } from "./support/cases.ts";
import { flatten, texts } from "../src/core/chart/scene.ts";

test("the series a thin error bar spans go unnamed", async () => {
  const fb: any = await stackedColumnComponent.fallback({
    ...DEFAULT_STACKED_COLUMN,
    series: ["Upper", "Mean", "Lower"].map((name) => ({
      name,
      color: "#156082",
      type: "line" as const,
    })),
    columns: [
      { label: "2024", values: [8, 6, 4] },
      { label: "2025", values: [9, 7, 5] },
    ],
    legendPosition: "series",
    cagrArrows: [],
    diffArrows: [],
    errorBars: [{ from: "Upper", to: "Lower" }],
  });
  const deck = await PowerPointPresentation.fromBytes(fb.deck);
  const walk = (xs: any[]): any[] =>
    xs.flatMap((x) => (x.type === "Group" ? walk(x.group.shapes.items) : [x]));
  const all = walk(deck.slides.items[0]!.shapes.items);
  const texts = all.map((s) => s.textFrame?.textRange?.text).filter(Boolean);
  assert.ok(texts.includes("Mean"));
  assert.ok(!texts.includes("Upper") && !texts.includes("Lower"), String(texts));
});

test("a football row missing one end draws no bar and labels nothing", () => {
  const c = cases.find((x) => x.name === "football")!;
  const s = structuredClone(DEFAULT_FOOTBALL_FIELD);
  s.columns[0]!.values = [s.columns[0]!.values[0]!, null];
  const shown = texts(c.scene!(s)).map((t) => t.lines.join(" "));
  const lone = s.columns[0]!.values[0]!;
  assert.ok(!shown.some((x) => x.includes(String(Math.round(lone)))), String(shown));
});

test("a football bar's end labels stay level with the bar, in its row", () => {
  const c = cases.find((x) => x.name === "football")!;
  for (const h of [300, 120, 60]) {
    const s = { ...structuredClone(DEFAULT_FOOTBALL_FIELD), heightPt: h };
    const scene = c.scene!(s);
    const bars = flatten(scene.marks).flatMap((m) => (m.kind === "rect" && m.role === "error-bar" ? [m.rect] : []));
    for (const t of texts(scene).filter((t) => t.role === "point-label")) {
      const cy = t.box.top + t.box.height / 2;
      assert.ok(bars.some((b) => cy >= b.top && cy <= b.top + b.height), `${t.lines.join(" ")} at ${h}pt`);
    }
  }
});
