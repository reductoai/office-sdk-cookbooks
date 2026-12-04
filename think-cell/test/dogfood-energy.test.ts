import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { DEFAULT_FOOTBALL_FIELD, ThinkCellDeck } from "../src/core/index.ts";
import { renderStackedColumn } from "../src/core/components/stacked-column.ts";
import { legible } from "../src/core/components/shared.ts";
import { DEFAULT_GANTT, renderGantt } from "../src/core/components/gantt.ts";
import { DEFAULT_TORNADO, renderTornado } from "../src/core/components/tornado.ts";

async function blankSlide() {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return deck.slides.add({ layoutId: blank.id });
}

type Slide = Awaited<ReturnType<typeof blankSlide>>;
const shapes = (slide: Slide, t: string) =>
  slide.shapes.items.filter((x) => x.textFrame?.textRange?.text === t);
const top = (slide: Slide, t: string) => shapes(slide, t)[0]!.top;

const base = {
  widthPt: 600,
  heightPt: 320,
  legendPosition: "series",
  decimals: 0,
  cagrArrows: [],
  diffArrows: [],
};

test("blank error bar and value line colours take the palette instead of throwing", async () => {
  const deck = await ThinkCellDeck.create({ palette: "navy" });
  const slide = deck.addSlide({ title: "Valuation", source: "" });
  await slide.addStackedColumn(
    {
      ...DEFAULT_FOOTBALL_FIELD,
      series: [
        { name: "Low", color: "", type: "line", lineStyle: "none", labels: "all" },
        { name: "High", color: "", type: "line", lineStyle: "none", labels: "all" },
      ],
      columns: [{ label: "DCF", values: [14, 17] }],
      errorBars: [{ from: "Low", to: "High", weight: 16, color: "" }],
      valueLine: { value: 12.4, label: "Offer", color: "" },
    },
    { slot: "full" },
  );
  assert.ok((await deck.toBytes()).length > 0);
});

test("crowded last-point labels stack in the points' order, level with the series names", async () => {
  const slide = await blankSlide();
  const names = ["Italy", "Germany", "France", "Spain", "Nordics"];
  const last = [88, 74, 72, 52, 45];
  renderStackedColumn(slide, {
    ...base,
    series: names.map((name) => ({ name, color: "#2E6E9E", type: "line", labels: "last" })),
    columns: [
      { label: "2022", values: [304, 235, 276, 168, 136] },
      { label: "2028", values: last },
    ],
  } as never);
  const ys = last.map((v) => top(slide, String(v)));
  assert.deepEqual(
    [...ys].sort((a, b) => a - b),
    ys,
  );
  for (const [i, n] of names.entries()) assert.ok(Math.abs(top(slide, n) - ys[i]!) < 3, n);
});

test("an area band that tapers to zero at the last point is still named", async () => {
  const slide = await blankSlide();
  renderStackedColumn(slide, {
    ...base,
    area: true,
    valueAxis: true,
    series: [
      { name: "Coal", color: "#1E3A5F" },
      { name: "Wind", color: "#7DB3D8" },
    ],
    columns: [
      { label: "2020", values: [440, 397] },
      { label: "2040", values: [0, 1300] },
    ],
  } as never);
  assert.equal(shapes(slide, "Coal").length, 1);
});

test("a pale line colour darkens for its name; a dark one stays", () => {
  assert.equal(legible("#1E3A5F"), "#1E3A5F");
  const pale = legible("#CBD5E1");
  assert.notEqual(pale, "#CBD5E1");
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(pale.slice(i, i + 2), 16));
  assert.ok(0.299 * r! + 0.587 * g! + 0.114 * b! <= 161);
});

test("the today line breaks around a milestone caption it would strike", async () => {
  const slide = await blankSlide();
  renderGantt(slide, {
    ...DEFAULT_GANTT,
    rangeStart: "2025-01-01",
    rangeEnd: "2026-12-31",
    today: "2025-07-20",
    rows: [{ workstream: "Dev", task: "FID", kind: "milestone", start: "2025-06-30" }],
  } as never);
  const caption = shapes(slide, "6/30/25")[0]!;
  const dashed = slide.shapes.items.filter(
    (x) => x.type === "Line" && x.lineFormat.presetDash === "dash",
  );
  assert.ok(dashed.length >= 2);
  for (const d of dashed)
    assert.ok(
      d.top >= caption.top + caption.height / 2 ||
        d.top + d.height <= caption.top + caption.height / 2,
    );
});

test("a tornado side with no change reads 0, not +0", async () => {
  const slide = await blankSlide();
  renderTornado(slide, {
    ...DEFAULT_TORNADO,
    mode: "delta",
    rows: [{ label: "Delay", left: -0.5, right: 0 }],
  } as never);
  assert.equal(shapes(slide, "+0").length, 0);
});
