import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { ChartDeck, insertChart, validateChartSpec } from "../src/core/index.ts";
import { DEFAULT_MEKKO, mekkoComponent, type MekkoState } from "../src/core/components/mekko.ts";

async function fallbackTexts(state: MekkoState): Promise<string[]> {
  const fb = await mekkoComponent.fallback(state);
  assert.equal(fb.kind, "group");
  const deck = await PowerPointPresentation.fromBytes((fb as { deck: Uint8Array }).deck);
  return deck.slides.items[0]!.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");
}

test("two charts drawn at once each keep their own locale's number format", async () => {
  const mekko = (locale: string | undefined, grouping?: boolean): MekkoState => ({
    ...DEFAULT_MEKKO,
    decimals: 1,
    columns: [{ label: "A", values: [1234.5, 10] }],
    series: DEFAULT_MEKKO.series.slice(0, 2),
    locale,
    grouping,
  });
  const [de, us, plain] = await Promise.all([
    fallbackTexts(mekko("de-DE")),
    fallbackTexts(mekko(undefined)),
    fallbackTexts(mekko("en-US", false)),
  ]);
  assert.ok(de.some((t) => t.includes("1.244,5")), de.join(" | "));
  // Thousands are grouped by default, in the default locale en-US.
  assert.ok(us.some((t) => t.includes("1,244.5")), us.join(" | "));
  assert.ok(plain.some((t) => t.includes("1244.5")), plain.join(" | "));
});

test("a deck's number format reaches native column charts and is not left behind", async () => {
  const deck = await ChartDeck.create({ locale: "de-DE" });
  const slide = deck.addSlide({ title: "t" });
  await slide.addStackedColumn({
    series: [{ name: "A", color: "" }],
    columns: [{ label: "X", values: [1234.5] }],
    decimals: 1,
    segmentLabels: "value",
  });
  const texts = slide.slide.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");
  assert.ok(texts.includes("1.234,5"), texts.join(" | "));
  const plain = await PowerPointPresentation.create();
  await insertChart(plain, {
    kind: "stackedColumn",
    state: {
      series: [{ name: "A", color: "#1E3A5F" }],
      columns: [{ label: "X", values: [1234.5] }],
      decimals: 1,
      segmentLabels: "value",
    },
  });
  const after = plain.slides.items[0]!.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");
  assert.ok(after.includes("1,234.5"), after.join(" | "));
});

test("a spec keeps the chart's own fallbacks, not the sample's optional fields", async () => {
  const deck = await PowerPointPresentation.create();
  deck.slides.add();
  const rows = [{ workstream: "W", task: "T", kind: "bar" as const, start: "2031-01-06", end: "2031-02-28" }];
  const { state } = await insertChart(deck, { kind: "gantt", state: { rows } }, { slide: 0 });
  // The sample's today line, owner column and date range describe the sample's rows.
  for (const field of ["today", "todayLabel", "showOwner", "showHarveyBalls", "rangeStart", "rangeEnd"])
    assert.equal((state as Record<string, unknown>)[field], undefined, field);
});

test("validation points a spec with the old numberFormat field to locale and grouping", () => {
  const r = validateChartSpec({
    kind: "pie",
    state: { slices: [{ label: "a", value: 1 }], numberFormat: { decimal: ",", group: "." } },
  } as never);
  assert.equal(r.ok, false);
  assert.match((r as { errors: string[] }).errors.join(), /numberFormat is gone: set locale/);
});

test("a template deck lays its slots out on its own slide size", async () => {
  const base = await PowerPointPresentation.create();
  base.pageSetup.resize(720, 540);
  const deck = ChartDeck.from(base, { palette: "emerald" });
  const slide = deck.addSlide({ title: "Four by three", source: "Source: test" });
  const left = await slide.addMekko(
    { series: DEFAULT_MEKKO.series.slice(0, 2), columns: [{ label: "A", values: [1, 2] }] },
    { slot: "left" },
  );
  const right = await slide.addMekko(
    { series: DEFAULT_MEKKO.series.slice(0, 2), columns: [{ label: "A", values: [1, 2] }] },
    { slot: "right" },
  );
  assert.ok(left.component && right.component);
  assert.ok(right.box.left + right.box.width <= 720 - 48 + 0.5, JSON.stringify(right.box));
  assert.ok(left.box.left + left.box.width < right.box.left);
  assert.throws(() => deck.addSlide({ title: "x", layout: "No such layout" }), /no slide layout/);
});

test("a connector needs component ends on its own slide", async () => {
  const deck = await ChartDeck.create();
  const slide = deck.addSlide({ title: "t" });
  const spec = { series: [{ name: "A", color: "" }], columns: [{ label: "X", values: [1] }] };
  const native = await slide.addStackedColumn(spec, { slot: "left" });
  const grouped = await slide.addStackedColumn(spec, { slot: "right", grouped: true });
  assert.equal(native.component, undefined);
  assert.ok(grouped.component);
  await assert.rejects(
    slide.addConnector({ element: native, point: "X||a" }, { element: grouped, point: "X||a" }),
    /grouped: true/,
  );
});
