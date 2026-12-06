import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import type { Slide } from "@reductoai/pptx/officejs";
import { Workbook } from "@reductoai/xlsx";
import * as core from "../src/core/index.ts";
import * as sc from "../src/core/components/column/index.ts";
import {
  ChartLibrary,
  applyFields,
  cagr,
  insertGlyph,
  parseStyleFile,
  readCharts,
  roundFlexibly,
  roundTo,
  saveSlides,
  setNumberFormat,
  syncNativeEdits,
  updateAgenda,
  updateChart,
} from "../src/core/index.ts";
import {
  breakLink,
  insertLinkedChart,
  linkText,
  relinkWorkbook,
  specFromRange,
  updateLinks,
} from "../src/excel/index.ts";

async function blank(): Promise<{
  deck: PowerPointPresentation;
  slide: Slide;
}> {
  const deck = await PowerPointPresentation.create();
  const layout = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return { deck, slide: deck.slides.add({ layoutId: layout.id }) };
}

const texts = (slide: Slide) => slide.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");

const SC: sc.StackedColumnState = {
  ...sc.DEFAULT_STACKED_COLUMN,
  segmentLabels: "value",
  cagrArrows: [],
  diffArrows: [],
  unitPrefix: "",
  unitSuffix: "",
  decimals: 1,
  series: [
    { name: "A", color: "#1E3A5F" },
    { name: "B", color: "#7DB3D8" },
  ],
  columns: [
    { label: "2023", values: [10.25, 5] },
    { label: "2024", values: [12, 6] },
  ],
};

function book(): Workbook {
  const wb = Workbook.create();
  const rows = [
    ["", "2023", "2024"],
    ["A", 10, 12],
    ["B", 5, 6],
  ];
  rows.forEach((r, i) => r.forEach((v, j) => wb.sheet(0).setValue(i, j, v as any)));
  return wb;
}

const allTexts = (slide: Slide): string[] =>
  slide.shapes.items.flatMap((s: any) =>
    (s.type === "Group" ? s.group.shapes.items : [s]).map(
      (x: any) => x.textFrame?.textRange?.text ?? "",
    ),
  );

test("Save to the library, then insert with source or destination formatting", async () => {
  const Lib = ChartLibrary;
  const lib = new Lib();
  lib.save(
    "rev",
    {
      kind: "stackedColumn",
      state: {
        series: [{ name: "A", color: "#123456" }],
        columns: [{ label: "x", values: [1] }],
      },
    },
    { tags: ["revenue"] },
  );
  assert.ok(lib.search("revenue").length === 1, "search");
  const json = lib.toJSON();
  const lib2 = Lib.fromJSON(json);
  const deck = await PowerPointPresentation.create();
  const src = await lib2.insert(deck, "rev", {
    formatting: "source",
    palette: "slate",
  });
  const dst = await lib2.insert(deck, "rev", {
    formatting: "destination",
    palette: "slate",
  });
  assert.ok(
    src.state.series[0].color === "#123456" && dst.state.series[0].color !== "#123456",
    "formatting",
  );
});

test("Open a deck and read every chart element's spec", async () => {
  const deck = await core.ChartDeck.create({});
  const s = deck.addSlide({ title: "t" });
  await s.addStackedColumn({ series: SC.series, columns: SC.columns });
  await s.addPie({
    slices: [
      { label: "a", value: 1 },
      { label: "b", value: 2 },
    ],
  } as any);
  const bytes = await deck.toBytes();
  const opened = await PowerPointPresentation.fromBytes(bytes);
  const found = readCharts(opened);
  assert.ok(
    found.length === 2 &&
      found.some((f: any) => f.kind === "stackedColumn") &&
      found.some((f: any) => f.kind === "pie"),
    JSON.stringify(found.map((f: any) => f.kind)),
  );
});

test("Edit a chart's data in an opened deck", async () => {
  const deck = await core.ChartDeck.create({});
  const s = deck.addSlide({ title: "t" });
  await s.addStackedColumn({
    series: SC.series,
    columns: SC.columns,
    segmentLabels: "value",
    decimals: 1,
  });
  const opened = await PowerPointPresentation.fromBytes(await deck.toBytes());
  const [c] = readCharts(opened);
  await updateChart(opened, c.id, {
    columns: [{ label: "2023", values: [77, 5] }, ...SC.columns.slice(1)],
  });
  const after = await PowerPointPresentation.fromBytes(await opened.toBytes());
  const t = after.slides.items.flatMap((sl) =>
    sl.shapes.items.map((x) => x.textFrame?.textRange?.text ?? ""),
  );
  assert.ok(t.includes("77.0") && !t.includes("10.3"), t.join("|"));
  assert.ok(readCharts(after).length === 1, "duplicate after update");
});

test("Create a chart from an Excel range", () => {
  const from = specFromRange;
  const spec = from("stackedColumn", book(), "Sheet1!A1:C3");
  const a = spec.state.series.findIndex((x: any) => x.name === "A");
  assert.ok(
    spec.state.series.length === 2 && spec.state.columns[1].values[a] === 12,
    JSON.stringify(spec.state.columns),
  );
});

test("Link a chart to a workbook, update, break", async () => {
  const deck = await PowerPointPresentation.create();
  const wb = book();
  const placed = await insertLinkedChart(
    deck,
    "stackedColumn",
    { name: "model.xlsx", workbook: wb, range: "Sheet1!A1:C3" },
    { segmentLabels: "value", decimals: 0 },
  );
  wb.sheet(0).setValue(1, 2, 99);
  const n = await updateLinks(deck, { "model.xlsx": wb });
  const t = texts(deck.slides.items[0]!);
  assert.ok(n === 1 && t.includes("99"), "update: " + t.join("|"));
  await breakLink(deck, placed.id);
  assert.ok((await updateLinks(deck, { "model.xlsx": wb })) === 0, "still linked");
});

test("Create a table from an Excel range", () => {
  const wb = book();
  wb.sheet(0).setValue(0, 0, "Item");
  const spec = specFromRange("table", wb, "Sheet1!A1:C3");
  assert.ok(spec.kind === "table" && spec.state.rows.length === 2, "table");
});

test("Round flexibly so totals add up", () => {
  const r = roundFlexibly([33.33, 33.33, 33.34], 0, 100);
  assert.ok(
    r.reduce((a: number, b: number) => a + b, 0) === 100 &&
      r.every((x: number) => Number.isInteger(x)),
    String(r),
  );
});

test("CAGR function", () => {
  assert.ok(Math.abs(cagr(100, 121, 2) - 0.1) < 1e-9, "cagr");
});

test("Save selected slides as a new presentation", async () => {
  const deck = await core.ChartDeck.create({});
  deck.addSlide({ title: "one" });
  deck.addSlide({ title: "two" });
  deck.addSlide({ title: "three" });
  const bytes = await saveSlides(deck.presentation, [1]);
  const out = await PowerPointPresentation.fromBytes(bytes);
  assert.ok(
    out.slides.items.length === 1 && texts(out.slides.items[0]!).includes("two"),
    "save slides",
  );
});

test("Decimal symbols per slide", async () => {
  const deck = await core.ChartDeck.create({});
  const s = deck.addSlide({
    title: "t",
    locale: "de-DE",
  });
  await s.addStackedColumn({
    series: [{ name: "A", color: "" }],
    columns: [{ label: "X", values: [1234.5] }],
    decimals: 1,
    segmentLabels: "value",
  });
  assert.ok(texts(s.slide).includes("1.234,5"), "slide format");
});

test("Load a style file", () => {
  const xml = `<?xml version="1.0"?><style><colorScheme name="Corp"><fillLst>
  <fill><color rgb="#112233"/></fill><fill><color rgb="#445566"/></fill></fillLst></colorScheme></style>`;
  const style = parseStyleFile(xml);
  assert.ok(
    style.palettes.Corp?.[0] === "#112233" && style.palettes.Corp.length === 2,
    JSON.stringify(style),
  );
});

test("File name and path fields", async () => {
  const { deck, slide } = await blank();
  slide.shapes.addTextBox("Source: {fileName} p.{slideNumber}", {
    left: 0,
    top: 0,
    width: 300,
    height: 20,
  });
  applyFields(deck, { fileName: "q3.pptx", path: "/x/q3.pptx" });
  assert.ok(texts(slide).includes("Source: q3.pptx p.1"), texts(slide).join("|"));
});

test("Insert a symbol glyph into text", async () => {
  const { slide } = await blank();
  const tb = slide.shapes.addTextBox("Status ", {
    left: 0,
    top: 0,
    width: 300,
    height: 20,
  });
  insertGlyph(tb, "check");
  assert.ok(tb.textFrame.textRange.text.endsWith("✓"), tb.textFrame.textRange.text);
});

test("Agenda chapter slides use a chosen layout", async () => {
  const deck = await core.ChartDeck.create({});
  const chapters = [
    { title: "Market", level: 0 },
    { title: "Plan", level: 0 },
  ];
  const slides = await (deck as any).addAgendaSlides(chapters, {
    layout: "Title Only",
    agendaId: "ag",
  });
  assert.ok(
    slides.length === 3 && slides.every((s: any) => s.slide.layout.name === "Title Only"),
    "agenda slides",
  );
  const n = await updateAgenda(deck.presentation, "ag", [
    { title: "Markets", level: 0 },
    { title: "Plan", level: 0 },
  ]);
  const found = readCharts(deck.presentation).filter((c: any) => c.kind === "agenda");
  assert.ok(
    n === 3 &&
      found[1].state.current === "Markets" &&
      found.every((c: any) => c.state.chapters[0].title === "Markets"),
    JSON.stringify(found.map((c: any) => c.state.current)),
  );
});

test("Smart text box and inline field from a linked cell", async () => {
  const { deck, slide } = await blank();
  const wb = book();
  const tb = slide.shapes.addTextBox("Revenue: x", {
    left: 0,
    top: 0,
    width: 200,
    height: 20,
  });
  linkText(deck, tb, { name: "m.xlsx", range: "Sheet1!B2" }, "Revenue: {}");
  wb.sheet(0).setValue(1, 1, 42);
  const n = await updateLinks(deck, { "m.xlsx": wb });
  assert.ok(n === 1 && tb.textFrame.textRange.text === "Revenue: 42", tb.textFrame.textRange.text);
});

test("Harvey ball linked to a cell", async () => {
  const deck = await PowerPointPresentation.create();
  const wb = book();
  wb.sheet(0).setValue(1, 1, 0.5);
  const p = await insertLinkedChart(
    deck,
    "symbol",
    { name: "m.xlsx", workbook: wb, range: "Sheet1!B2:B2" },
    { kind: "harvey" },
  );
  assert.ok((p.state as any).fill === 0.5, "fill " + (p.state as any).fill);
});

test("Rebind links to a renamed workbook", async () => {
  const deck = await PowerPointPresentation.create();
  const wb = book();
  await insertLinkedChart(deck, "stackedColumn", {
    name: "old.xlsx",
    workbook: wb,
    range: "Sheet1!A1:C3",
  });
  relinkWorkbook(deck, "old.xlsx", "new.xlsx");
  assert.ok((await updateLinks(deck, { "new.xlsx": wb })) === 1, "rebind");
});

test("Round up/down/nearest to a multiple", () => {
  const r = roundTo;
  assert.ok(
    r(1.23, 0.1, "up") === 1.3 && r(1.27, 0.1, "down") === 1.2 && r(1.25, 0.5, "nearest") === 1.5,
    "roundTo",
  );
});

test("Set comma format for the entire presentation", async () => {
  const deck = await core.ChartDeck.create({});
  const s = deck.addSlide({ title: "t" });
  await s.addStackedColumn({
    series: [{ name: "A", color: "" }],
    columns: [{ label: "X", values: [1234.5] }],
    decimals: 1,
    segmentLabels: "value",
  });
  await setNumberFormat(deck.presentation, { locale: "de-DE" });
  assert.ok(
    allTexts(deck.presentation.slides.items[0]!).includes("1.234,5"),
    allTexts(deck.presentation.slides.items[0]!).join("|"),
  );
  // Grouping off keeps the locale's decimal comma.
  await setNumberFormat(deck.presentation, { grouping: false });
  assert.ok(allTexts(deck.presentation.slides.items[0]!).includes("1234,5"), allTexts(deck.presentation.slides.items[0]!).join("|"));
});

test("Fields in master and layout", async () => {
  const { deck } = await blank();
  const lay = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  lay.shapes.addTextBox("{fileName}", {
    left: 0,
    top: 0,
    width: 100,
    height: 20,
  });
  applyFields(deck, { fileName: "q3.pptx" });
  assert.ok(
    lay.shapes.items.some((x) => x.textFrame?.textRange?.text === "q3.pptx"),
    "layout field",
  );
});

test("Save Slides drops unused layouts", async () => {
  const deck = await core.ChartDeck.create({});
  deck.addSlide({ title: "one" });
  const out = await PowerPointPresentation.fromBytes(await saveSlides(deck.presentation, [0]));
  assert.ok(
    out.slideMasters.items[0]!.layouts.items.length === 1,
    "layouts: " + out.slideMasters.items[0]!.layouts.items.length,
  );
});

test("Regenerate labels after a native chart data edit", async () => {
  const deck = await core.ChartDeck.create({});
  const s = deck.addSlide({ title: "t" });
  await s.addStackedColumn({
    series: [{ name: "A", color: "" }],
    columns: [
      { label: "X", values: [10] },
      { label: "Y", values: [20] },
    ],
    segmentLabels: "value",
    decimals: 0,
  });
  const chart = s.slide.shapes.items.find((x: any) => x.type === "Chart") as any;
  assert.ok(chart, "no native chart");
  chart.getChart().series.items[0].values = [10, 55];
  const n = await syncNativeEdits(deck.presentation);
  assert.ok(n === 1 && allTexts(s.slide).includes("55"), allTexts(s.slide).join("|"));
});
