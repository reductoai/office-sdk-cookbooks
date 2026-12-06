import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import type { Slide } from "@reductoai/pptx/officejs";
import * as core from "../src/core/index.ts";
import * as sc from "../src/core/components/column/index.ts";
import * as wf from "../src/core/components/waterfall.ts";
import * as bub from "../src/core/components/bubble.ts";
import * as gantt from "../src/core/components/gantt.ts";
import * as table from "../src/core/components/table.ts";
import {
  bubbleDrawOrder,
  cycleSymbol,
  deleteGanttRow,
  fitScaleToData,
  insertGanttRow,
  resetScale,
  restoreLabel,
  sameScale,
} from "../src/core/index.ts";

async function blank(): Promise<{
  deck: PowerPointPresentation;
  slide: Slide;
}> {
  const deck = await PowerPointPresentation.create();
  const layout = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  return { deck, slide: deck.slides.add({ layoutId: layout.id }) };
}

const texts = (slide: Slide) => slide.shapes.items.map((s) => s.textFrame?.textRange?.text ?? "");

const deepTexts = (slide: Slide): string[] => {
  const walk = (xs: any[]): any[] =>
    xs.flatMap((x) => (x.type === "Group" ? walk(x.group.shapes.items) : [x]));
  return walk(slide.shapes.items).map((s) => s.textFrame?.textRange?.text ?? "");
};

const byText = (slide: Slide, t: string) =>
  slide.shapes.items.find((s) => s.textFrame?.textRange?.text === t);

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

async function drawSC(state: Partial<sc.StackedColumnState>): Promise<Slide> {
  const { slide } = await blank();
  sc.renderStackedColumn(slide, { ...SC, ...state } as sc.StackedColumnState);
  return slide;
}

const WF: any = { ...wf.DEFAULT_WATERFALL };

async function drawWF(state: any): Promise<Slide> {
  const deck = await PowerPointPresentation.create();
  await core.insertChart(deck, {
    kind: "waterfall",
    state: { series: WF.series, columns: WF.columns, ...state },
  } as any);
  return deck.slides.items[0]!;
}

const allTexts = (slide: Slide): string[] =>
  slide.shapes.items.flatMap((s: any) =>
    (s.type === "Group" ? s.group.shapes.items : [s]).map(
      (x: any) => x.textFrame?.textRange?.text ?? "",
    ),
  );

test("Type over a label: manual text replaces the linked value", async () => {
  const s = await drawSC({
    labels: [{ series: "A", category: "2024", text: "~12" }],
  } as any);
  assert.ok(texts(s).includes("~12") && !texts(s).includes("12.0"), "override text not drawn");
});

test("Restore a manual label to its linked value", async () => {
  const restore = restoreLabel;
  const st = restore(
    { ...SC, labels: [{ series: "A", category: "2024", text: "~12" }] },
    "A",
    "2024",
  );
  const s = await drawSC(st);
  assert.ok(texts(s).includes("12.0"), "linked value not back");
});

test("Remove one label (per point)", async () => {
  const s = await drawSC({
    labels: [{ series: "B", category: "2023", hidden: true }],
  } as any);
  assert.ok(!texts(s).includes("5.0") && texts(s).includes("6.0"), "label not hidden");
});

test("Override or hide a column total", async () => {
  const s = await drawSC({
    showTotals: true,
    labels: [{ series: "total", category: "2023", text: "≈15" }],
  } as any);
  assert.ok(texts(s).includes("≈15"), "total override missing");
});

test("Number format on one datasheet cell", async () => {
  const s = await drawSC({
    labels: [{ series: "A", category: "2023", decimals: 2, suffix: "%" }],
  } as any);
  assert.ok(texts(s).includes("10.25%"), texts(s).join("|"));
});

test("Move a label manually (offset)", async () => {
  const a = byText(await drawSC({}), "12.0")!;
  const b = byText(
    await drawSC({
      labels: [{ series: "A", category: "2024", dx: 30, dy: -20 }],
    } as any),
    "12.0",
  )!;
  assert.ok(
    Math.abs(b.left - a.left - 30) < 1 && Math.abs(b.top - a.top + 20) < 1,
    "label not moved",
  );
});

test("A moved label far from its segment gets a leader line", async () => {
  const s = await drawSC({
    labels: [{ series: "A", category: "2024", dx: 120, dy: 0, leader: true }],
  } as any);
  assert.ok(
    s.shapes.items.some((x) => x.name?.startsWith("cc-leader")),
    "no leader line",
  );
});

test("Rotate category labels 90/270", async () => {
  const s = await drawSC({ categoryLabelAngle: 270 } as any);
  assert.ok(byText(s, "2024")?.rotation === 270, "category label not rotated");
});

test("Set the value axis tick interval", async () => {
  const s = await drawSC({
    valueAxis: true,
    gridlines: true,
    majorUnit: 5,
    axisMax: 20,
  } as any);
  const ticks = ["0", "5", "10", "15", "20"].filter((t) => byText(s, t));
  assert.ok(ticks.length === 5 && !byText(s, "2.5"), "ticks: " + texts(s).join("|"));
});

test("Remove the value axis tick marks", async () => {
  const s = await drawSC({ valueAxis: true, tickMarks: false } as any);
  assert.ok(!s.shapes.items.some((x) => x.name?.startsWith("cc-tick")), "tick marks drawn");
  const s2 = await drawSC({ valueAxis: true });
  assert.ok(
    s2.shapes.items.some((x) => x.name?.startsWith("cc-tick")),
    "tick marks are not named cc-tick",
  );
});

test("Fit Scale to Data", () => {
  const fit = fitScaleToData;
  const st = fit({ ...sc.DEFAULT_LINE_CHART, axisMin: -100, axisMax: 1e6 });
  assert.ok(st.axisMin === undefined && st.axisMax === undefined, "manual scale kept");
});

test("Same Scale across charts, and reset one", () => {
  const same = sameScale;
  const reset = resetScale;
  const [a] = same([
    SC,
    {
      ...SC,
      columns: SC.columns.map((c) => ({
        ...c,
        values: c.values.map((v) => (v ?? 0) * 4),
      })),
    },
  ]);
  assert.ok(a.axisMax > 0 && reset(a).axisMax === undefined, "reset failed");
});

test("Value line on a waterfall", async () => {
  const { slide } = await blank();
  wf.renderWaterfall(slide, {
    ...wf.DEFAULT_WATERFALL,
    valueLine: { value: 50, label: "Target" },
  } as any);
  assert.ok(byText(slide, "Target"), "no value line label");
});

test("Override a waterfall label", async () => {
  const { slide } = await blank();
  const c = wf.DEFAULT_WATERFALL.columns[0]!;
  wf.renderWaterfall(slide, {
    ...wf.DEFAULT_WATERFALL,
    labels: [{ category: c.label, text: "base!" }],
  } as any);
  assert.ok(byText(slide, "base!"), "no waterfall override");
});

test("Make diameter represent size", async () => {
  const a = await bub.bubbleMatrixComponent.fallback({
    ...bub.DEFAULT_BUBBLE_MATRIX,
    sizeLegend: null,
  });
  const b = await bub.bubbleMatrixComponent.fallback({
    ...bub.DEFAULT_BUBBLE_MATRIX,
    sizeLegend: null,
    sizeMeasure: "diameter",
  } as any);
  assert.ok(JSON.stringify(a) !== JSON.stringify(b), "diameter mode draws the same");
});

test("Bring a bubble to front", () => {
  const order = bubbleDrawOrder;
  const pts = bub.DEFAULT_BUBBLE_MATRIX.points;
  const last = order({
    ...bub.DEFAULT_BUBBLE_MATRIX,
    front: [pts[0]!.label],
  }).at(-1);
  assert.ok(last.label === pts[0]!.label, "not in front");
});

test("Remove one legend entry", async () => {
  const g = bub.DEFAULT_BUBBLE_MATRIX.groups[0]!.name;
  const fb: any = await bub.bubbleMatrixComponent.fallback({
    ...bub.DEFAULT_BUBBLE_MATRIX,
    legendHidden: [g],
  } as any);
  const d = await PowerPointPresentation.fromBytes(fb.deck);
  assert.ok(!texts(d.slides.items[0]! as any).includes(g), "legend entry still drawn");
});

test("Value labels on the right, manual range, axis break", async () => {
  const fb: any = await bub.bubbleMatrixComponent.fallback({
    ...bub.DEFAULT_BUBBLE_MATRIX,
    ySuffix: "",
    yLabelSide: "right",
    yBreak: { from: 1.2, to: 3.2 },
    points: [
      {
        label: "A",
        x: 0.5,
        y: 0.6,
        size: 5,
        group: bub.DEFAULT_BUBBLE_MATRIX.groups[0]!.name,
      },
      {
        label: "B",
        x: 2.3,
        y: 3.2,
        size: 1,
        group: bub.DEFAULT_BUBBLE_MATRIX.groups[0]!.name,
      },
    ],
  } as any);
  const d = await PowerPointPresentation.fromBytes(fb.deck);
  const t = texts(d.slides.items[0]! as any);
  assert.ok(t.includes("3.2") && !t.includes("2.0"), "no axis break");
  const ranged: any = await bub.bubbleMatrixComponent.fallback({
    ...bub.DEFAULT_BUBBLE_MATRIX,
    ySuffix: "",
    yMin: -1,
    yMax: 5,
  } as any);
  const r = await PowerPointPresentation.fromBytes(ranged.deck);
  assert.ok(
    texts(r.slides.items[0]! as any).some((s: string) => /^-1(\.0+)?$/.test(s)),
    "manual range ignored",
  );
});

test("Add labels to one area series; Percent cells", async () => {
  const area = sc.DEFAULT_AREA_100_CHART;
  const s = await drawSC({
    ...area,
    series: area.series.map((x, i) => ({
      ...x,
      labels: i === 0 ? ("all" as const) : undefined,
    })),
    segmentLabels: "none",
    // A Percent-formatted category: its values are points of 100%, not shares of its sum.
    columns: area.columns.map((c, i) => (i === 0 ? { ...c, hundred: 100 } : c)),
  });
  const t = texts(s as any);
  assert.ok(t.includes("42%"), "first category not read as percent points");
  assert.ok(t.includes("100%"), "no percent axis");
});

test("Drag a partition end onto a point", async () => {
  const p = bub.DEFAULT_SCATTER.points[0]!;
  const fb: any = await bub.bubbleMatrixComponent.fallback({
    ...bub.DEFAULT_SCATTER,
    trendline: false,
    partitions: [{ from: [p.x - 10, p.y - 5], to: p.label }],
  });
  const d = await PowerPointPresentation.fromBytes(fb.deck);
  const lines = d.slides.items[0]!.shapes.items.filter((s: any) => s.type === "Line");
  assert.ok(lines.length > 0, "no partition line");
});

test("Date line on a Gantt chart", async () => {
  const fb: any = await gantt.ganttComponent.fallback({
    ...gantt.DEFAULT_GANTT,
    dateLines: [{ date: gantt.DEFAULT_GANTT.rows[0]!.start, label: "Launch" }],
  } as any);
  const d = await PowerPointPresentation.fromBytes(fb.deck);
  assert.ok(texts(d.slides.items[0]! as any).includes("Launch"), "no date line");
});

test("Several bars on one row, dashed bars, empty rows and separators", async () => {
  const fb: any = await gantt.ganttComponent.fallback({
    ...gantt.DEFAULT_GANTT,
    rows: [
      {
        ...{
          workstream: "",
          task: "Build",
          kind: "bar",
          start: "2026-02-02",
          end: "2026-02-20",
        },
        items: [
          {
            kind: "bar",
            style: "dashed",
            start: "2026-02-23",
            end: "2026-03-06",
          },
        ],
        separator: true,
      },
      { workstream: "", task: "Later", kind: "none", start: "" },
    ],
  } as any);
  const d = await PowerPointPresentation.fromBytes(fb.deck);
  const shapes = (d.slides.items[0]! as any).shapes.items.flatMap((x: any) =>
    x.type === "Group" ? x.group.shapes.items : [x],
  );
  assert.ok(
    shapes.some((x: any) => x.lineFormat?.presetDash === "dash" && x.type !== "Line"),
    "no dashed bar",
  );
  assert.ok(texts(d.slides.items[0]! as any).includes("Later"), "empty row dropped");
  const bad = core.validateChartSpec({
    kind: "gantt",
    state: {
      rows: [
        {
          workstream: "",
          task: "A",
          kind: "bar",
          start: "2026-01-01",
          style: "dotted",
        },
      ],
    },
  } as any);
  assert.ok(!bad.ok, "bad style accepted");
});

test("Choose the timeline scale (week calendar)", async () => {
  const fb: any = await gantt.ganttComponent.fallback({
    ...gantt.DEFAULT_GANTT,
    scale: ["year", "quarter"],
  } as any);
  const d = await PowerPointPresentation.fromBytes(fb.deck);
  const t = texts(d.slides.items[0]! as any);
  assert.ok(
    t.some((x) => /^Q[1-4]$/.test(x)) && !t.some((x) => /^(Jan|Feb|Mar)$/.test(x)),
    "scale not honoured",
  );
});

test("Insert a bracket: a right bracket turned 90°, a pointer and its dates; or a curly brace", async () => {
  const rows = (style?: string) => [
    {
      workstream: "",
      task: "Build",
      kind: "bar",
      start: "2026-01-05",
      end: "2026-01-30",
    },
    {
      workstream: "",
      task: "Window",
      kind: "bracket",
      start: "2026-01-07",
      end: "2026-01-24",
      ...(style ? { bracketStyle: style } : {}),
    },
  ];
  const at = async (style?: string) => {
    const deck = await PowerPointPresentation.create();
    await core.insertChart(deck, {
      kind: "gantt",
      state: { rows: rows(style), locale: "en-US" },
    } as any);
    return deck.slides.items[0]!;
  };
  const walk = (xs: any[]): any[] =>
    xs.flatMap((x) => {
      let k;
      try {
        k = x.type;
      } catch {}
      return k === "Group" ? walk(x.group.shapes.items) : [x];
    });
  const geo = (s: Slide, t: string) =>
    walk(s.shapes.items).filter((x: any) => {
      try {
        return x.geometricShapeType === t;
      } catch {
        return false;
      }
    });
  const sq = await at();
  const br = geo(sq, "RightBracket");
  assert.ok(
    br.length === 1 && br[0]!.rotation === 90 && br[0]!.adjustments.get(0) === 0,
    "square bracket",
  );
  assert.ok(geo(sq, "Triangle").length >= 1, "pointer");
  const words = walk(sq.shapes.items).map((x: any) => {
    try {
      return x.textFrame.textRange.text as string;
    } catch {
      return "";
    }
  });
  assert.ok(
    words.includes("Jan 7 - Jan 24"),
    "dates: " + words.join("|"),
  );
  const cu = await at("curly");
  assert.ok(
    geo(cu, "RightBrace").length === 1 && geo(cu, "RightBracket").length === 0,
    "curly brace",
  );
});

test("Attach a bracket with dates to a shaded range; a bar past the range ends in an arrow", async () => {
  const deck = await PowerPointPresentation.create();
  await core.insertChart(deck, {
    kind: "gantt",
    state: {
      locale: "en-US",
      rangeStart: "2026-12-06",
      rangeEnd: "2027-02-13",
      shading: [{ start: "2027-01-14", end: "2027-01-31", bracket: true }],
      rows: [
        {
          workstream: "",
          task: "Run",
          kind: "bar",
          start: "2027-02-04",
          end: "2027-02-21",
          dates: true,
        },
      ],
    },
  } as any);
  const all = (xs: any[]): any[] =>
    xs.flatMap((x) => {
      let k;
      try {
        k = x.type;
      } catch {}
      return k === "Group" ? all(x.group.shapes.items) : [x];
    });
  const shapes = all(deck.slides.items[0]!.shapes.items);
  const kind = (t: string) =>
    shapes.filter((x: any) => {
      try {
        return x.geometricShapeType === t;
      } catch {
        return false;
      }
    });
  const text = shapes.map((x: any) => {
    try {
      return x.textFrame.textRange.text as string;
    } catch {
      return "";
    }
  });
  assert.ok(kind("RightBracket").length === 1, "shade bracket");
  assert.ok(text.includes("Jan 14, 2027 - Jan 31, 2027"), "shade dates");
  assert.ok(kind("RightArrow").length === 1, "run-on arrow");
  assert.ok(text.includes("Feb 4, 2027 - Feb 21, 2027"), "run-on dates");
});

test("Pin a task's end to another task's end by row; moving the driver moves it, and a bad reference is refused", async () => {
  const bar = (start: string, end: string, extra = {}) => ({
    workstream: "",
    task: "Label",
    kind: "bar",
    start,
    end,
    ...extra,
  });
  const rows = core.resolveAnchors([
    bar("2026-12-29", "2027-01-04"),
    bar("2026-12-15", "2026-12-31", { anchor: { end: "row:0:0|end" } }),
  ] as any);
  assert.ok(rows[1]!.end === "2027-01-04" && rows[1]!.start === "2026-12-15", "end follows driver");
  const bad = core.validateChartSpec({
    kind: "gantt",
    state: {
      rows: [bar("2026-12-01", "2026-12-05", { anchor: { end: "row:9:0|end" } })],
    },
  } as any);
  assert.ok(!bad.ok, "bad anchor refused");
});

test("Join one task's end to another's start with a universal connector, straight or with one bend; rows with the same name stay apart", async () => {
  const deck = await core.ChartDeck.create({});
  const s = deck.addSlide({ title: "t" });
  const row = (start: string, end: string) => ({
    workstream: "",
    task: "Label",
    kind: "bar",
    start,
    end,
  });
  const chart = await s.addGantt(
    {
      rows: [row("2026-12-22", "2026-12-28"), row("2026-12-01", "2026-12-14")],
    } as any,
    { grouped: true },
  );
  const ids = core.connectPoints(chart.type, chart.state).map((p: any) => p.id);
  assert.ok(ids.includes("row:1:0|end") && !ids.includes("Label|end"), "row ids");
  const c = await s.addConnector(
    { element: chart, point: "row:1:0|end" },
    { element: chart, point: "row:0:0|start" },
    { route: "vertical" },
  );
  const st = c.state as any;
  assert.ok(st.dash === "lgDash" && st.weight === 0.25 && st.arrows === "none", "default connector look");
  assert.ok(st.a.y > st.b.y && st.a.x < st.b.x, "end below and left of start");
});

test("Stretch one Responsible label over several rows: an upright bracket, a pointer and the label beside it", async () => {
  const deck = await PowerPointPresentation.create();
  await core.insertChart(deck, {
    kind: "gantt",
    state: {
      ownerBrackets: [{ from: "Design", to: "Test", label: "Product team" }],
      rows: [
        {
          workstream: "",
          task: "Design",
          kind: "bar",
          start: "2026-12-05",
          end: "2027-01-10",
          owner: "Ann",
        },
        {
          workstream: "",
          task: "Build",
          kind: "bar",
          start: "2027-01-05",
          end: "2027-02-01",
        },
        {
          workstream: "",
          task: "Test",
          kind: "bar",
          start: "2027-01-20",
          end: "2027-02-10",
        },
        {
          workstream: "",
          task: "Launch",
          kind: "milestone",
          start: "2027-02-20",
          owner: "Release team",
        },
      ],
    },
  } as any);
  const walk = (xs: any[]): any[] =>
    xs.flatMap((x) => {
      let k;
      try {
        k = x.type;
      } catch {}
      return k === "Group" ? walk(x.group.shapes.items) : [x];
    });
  const all = walk(deck.slides.items[0]!.shapes.items);
  const geo = (t: string) =>
    all.filter((x: any) => {
      try {
        return x.geometricShapeType === t;
      } catch {
        return false;
      }
    });
  const br = geo("RightBracket");
  assert.ok(
    br.length === 1 && br[0].rotation === 0 && br[0].height > br[0].width * 10,
    "upright bracket",
  );
  assert.ok(
    geo("Triangle").some((t: any) => t.rotation === 90),
    "pointer",
  );
  const words = all.map((x: any) => {
    try {
      return x.textFrame.textRange.text as string;
    } catch {
      return "";
    }
  });
  assert.ok(
    words.includes("Product team") && words.includes("Release team") && !words.includes("Ann"),
    "labels: " + words.join("|"),
  );
  const bad = core.validateChartSpec({
    kind: "gantt",
    state: {
      rows: [{ workstream: "", task: "A", kind: "bar", start: "2026-01-01" }],
      ownerBrackets: [{ from: "A", to: "Nope", label: "x" }],
    },
  } as any);
  assert.ok(!bad.ok, "validation");
});

test("Insert and delete Gantt rows", () => {
  const ins = insertGanttRow;
  const del = deleteGanttRow;
  const n = gantt.DEFAULT_GANTT.rows.length;
  const a = ins(gantt.DEFAULT_GANTT, 1, {
    workstream: "X",
    task: "New",
    kind: "bar",
    start: "2025-01-01",
    end: "2025-02-01",
  });
  assert.ok(
    a.rows.length === n + 1 && a.rows[1].task === "New" && del(a, 1).rows.length === n,
    "row ops",
  );
});

test("Per-cell number format and deleting a cell", async () => {
  const t = table.DEFAULT_TABLE;
  const ci = t.columns.findIndex((c) => c.kind === "number");
  assert.ok(ci >= 0, "no number column");
  const fb: any = await table.tableComponent.fallback({
    ...t,
    cellFormats: {
      [table.cellKey(String(t.rows[0]![0]), t.columns[ci]!.header)]: {
        prefix: "#",
        decimals: 3,
      },
    },
  } as any);
  const d = await PowerPointPresentation.fromBytes(fb.deck);
  assert.ok(
    texts(d.slides.items[0]! as any).some((x) => /^#\d+\.\d{3}/.test(x)),
    "cell format ignored",
  );
  assert.ok(table.setTableCell(t, 0, ci, null).rows[0]![ci] === null, "delete cell");
});

test("Add Total Difference Arrow", async () => {
  const cols = WF.columns;
  const s = await drawWF({
    arrows: [
      {
        from: cols[0].label,
        to: cols[cols.length - 1].label,
        mode: "delta",
        kind: "total",
      },
    ],
  });
  assert.ok(
    allTexts(s).some((t) => /^[+−-]/.test(t)),
    allTexts(s).join("|"),
  );
});

test("Add CAGR Arrow, reattach it", async () => {
  const cols = WF.columns;
  const s = await drawWF({
    cagrArrows: [{ from: cols[0].label, to: cols[1].label }],
  });
  assert.ok(
    // B2B to B2C are no periods: the rate is per category step, not per year.
    allTexts(s).some((t) => t.endsWith("per period")),
    allTexts(s).join("|"),
  );
});

test("Reattach a level arrow, connector at the bottom", async () => {
  const cols = WF.columns;
  const last = cols[cols.length - 1].label;
  const s = await drawWF({
    arrows: [{ from: last, to: last, toEnd: "bottom", mode: "percent" }],
  });
  assert.ok(allTexts(s).includes("-100%"), allTexts(s).join("|"));
  const flipped = await drawWF({
    columns: cols.map((c: any, i: number) => (i === 0 ? { ...c, reversed: true } : c)),
  });
  assert.ok(allTexts(flipped).includes("-19"), allTexts(flipped).join("|"));
});

test("Drag a segment label above its column", async () => {
  const cols = WF.columns;
  const s = await drawWF({
    labels: [
      {
        series: WF.series[0].name,
        category: cols[1].label,
        placement: "above",
      },
    ],
  });
  assert.ok(
    s.shapes.items
      .flatMap((x: any) => (x.type === "Group" ? x.group.shapes.items : [x]))
      .some((x: any) => x.name === "cc-leader" && x.height > 0),
    "no leader into the column",
  );
});

test("Remove one category caption", async () => {
  const s = await drawSC({
    labels: [{ on: "category", category: "2023", hidden: true }],
  } as any);
  assert.ok(!texts(s).includes("2023") && texts(s).includes("2024"), texts(s).join("|"));
});

test("Rotate category labels", async () => {
  const s = await drawSC({ categoryLabelAngle: 90 } as any);
  assert.ok(
    byText(s, "2023")?.rotation === 270 || byText(s, "2023")?.textFrame?.orientation !== undefined,
    "rot",
  );
});

test("Doughnut hole, rotation, pulled slice", async () => {
  const deck = await PowerPointPresentation.create();
  const p = await core.insertChart(deck, {
    kind: "pie",
    state: {
      slices: [
        { label: "a", value: 1 },
        { label: "b", value: 3 },
      ],
      holePct: 50,
      rotation: 90,
      pulled: "a",
    },
  } as any);
  assert.ok((p.state as any).holePct === 50 && (p.state as any).pulled === "a", "pie");
});

test("Move to Other Series; the cutoff handle", async () => {
  const deck = await PowerPointPresentation.create();
  const state = {
    series: [
      { name: "A", color: "#156082" },
      { name: "B", color: "#E97132" },
      { name: "C", color: "#196B24" },
    ],
    columns: [
      { label: "X", values: [4, 6, 13] },
      { label: "Y", values: [6, 2, 37] },
    ],
    other: { series: ["B"], columns: [0] },
  };
  await core.insertChart(deck, { kind: "mekko", state } as any);
  const s = deck.slides.items[0]! as any;
  const t = deepTexts(s);
  assert.ok(t.includes("Other") && t.includes("B"), "Other or merged name missing");
  const bad = core.validateChartSpec({
    kind: "mekko",
    state: { ...state, other: { series: ["Z"], columns: [5] } },
  } as any);
  assert.ok(!bad.ok && bad.errors.length >= 2, "bad Other accepted");
});

test("Double-click cycles checkbox and Harvey ball", () => {
  const cyc = cycleSymbol;
  const h = cyc({ ...core.DEFAULT_HARVEY_BALL, fill: 1 });
  assert.ok(h.fill === 0, "harvey wraps: " + h.fill);
  const c0 = { ...core.DEFAULT_HARVEY_BALL, kind: "check", mark: "check" };
  const c1 = cyc(c0);
  assert.ok(c1.mark !== "check", "check cycles");
});
