import "./support/license.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { insertChart, readCharts, updateChart } from "../src/core/insert.ts";
import {
  compile,
  plot,
  bars,
  line,
  averageLine,
  tableRow,
  netLine,
  dumbbell,
  slopegraph,
  pareto,
  heatmap,
  boxPlot,
  boxStats,
  funnel,
  treemap,
  bump,
  smallMultiples,
  type ChartSpec,
} from "../src/core/library.ts";
import { flatten, texts } from "../src/core/chart/scene.ts";

const matrix = {
  columns: ["Jan", "Feb", "Mar"],
  rows: [
    { label: "A", values: [10, 30, 20] },
    { label: "B", values: [20, 10, 40] },
  ],
};
const items = [
  { label: "A", value: 10 },
  { label: "B", value: 30 },
  { label: "C", value: 20 },
];
const pairs = [
  { label: "A", before: 10, after: 20 },
  { label: "B", before: 15, after: 4 },
];
const bridge: ChartSpec = {
  kind: "waterfall",
  state: {
    orientation: "bar",
    series: [{ name: "Profit", color: "#184C34" }],
    columns: [
      { kind: "step", label: "Open", values: [20] },
      { kind: "step", label: "Loss", values: [-25] },
      { kind: "total", label: "Close" },
    ],
    arrows: [{ from: "Open", to: "Close", mode: "delta" }],
  },
};
const all = (spec: ChartSpec) => flatten(compile(spec).marks);

test("paired observations use one connector without caps and preserve endpoints", () => {
  const m = all(dumbbell({ data: pairs }));
  assert.equal(m.filter((x) => x.role === "error-bar").length, 2);
  assert.equal(m.filter((x) => x.role === "marker").length, 4);
  assert.deepEqual(
    slopegraph({ data: pairs }).state.columns.map((c) => c.values),
    [
      [10, 15],
      [20, 4],
    ],
  );
});
test("Pareto sorts a copy, accumulates percentages and pins the second scale", () => {
  const spec = pareto({ data: items });
  assert.deepEqual(
    spec.state.columns.map((c) => c.label),
    ["B", "C", "A"],
  );
  assert.deepEqual(spec.state.columns.at(-1)?.values, [10, 100]);
  assert.equal(spec.state.secondaryAxisMax, 100);
  assert.equal(items[0]!.label, "A");
  assert.throws(() => pareto({ data: [{ label: "A", value: -2 }] }), /nonnegative/);
});
test("box statistics interpolate quartiles, exclude outliers and handle constant samples", () => {
  assert.deepEqual(boxStats([100, 1, 4, 2, 3, 5]), {
    low: 1,
    high: 5,
    q1: 2.25,
    q3: 4.75,
    median: 3.5,
    outliers: [100],
  });
  assert.deepEqual(boxStats([3]).outliers, []);
  assert.throws(() => boxStats([]));
  assert.equal(
    all(boxPlot({ rows: [{ label: "X", values: [1, 1, 1, 1, 2] }] })).filter((m) => m.role === "outlier").length,
    1,
  );
});
test("area, stage widths, ranks, shared panel scales and missing cells", () => {
  const tiles = all(treemap({ items })).filter((m) => m.kind === "rect" && m.role === "tile");
  for (const m of tiles)
    if (m.kind === "rect") {
      const area = m.rect.width * m.rect.height;
      const scene = compile(treemap({ items }));
      assert.ok(
        Math.abs(area / (scene.width * scene.height) - items.find((i) => i.label === m.key)!.value / 60) < 1e-8,
      );
    }
  const stages = all(funnel({ items })).flatMap((m) => (m.kind === "rect" ? [m.rect.width] : []));
  assert.ok(Math.abs(stages[0]! * 3 - stages[1]!) < 1e-7);
  const rank = all(bump(matrix)).find((m) => m.role === "rank" && m.key === "A");
  assert.ok(rank?.kind === "path" && rank.points[0]!.y > rank.points[1]!.y);
  const paths = all(smallMultiples(matrix)).flatMap((m) => (m.kind === "path" ? [m.points] : []));
  assert.equal(paths[0]![0]!.y, paths[1]![1]!.y);
  assert.throws(() => heatmap({ ...matrix, columns: ["X"] }), /one value/);
  assert.throws(() => treemap({ items: [] }));
  assert.throws(() => funnel({ items: [{ label: "None", value: 0 }] }), /positive/);
});
test("elapsed time controls line coordinates, including leap day", () => {
  function dated(dates: string[]) {
    return plot({
      dateAxis: true,
      layers: [
        line(
          dates.map((x, i) => ({ x, y: i + 1 })),
          { marker: "circle" },
        ),
      ],
    });
  }
  const xs = all(dated(["2024-02-28", "2024-03-01", "2024-03-07"])).flatMap((m) =>
    m.kind === "marker" ? [m.at.x] : [],
  );
  assert.equal(xs.length, 3);
  assert.ok(Math.abs((xs[1]! - xs[0]!) / (xs[2]! - xs[0]!) - 0.25) < 1e-8);
  for (const dates of [
    ["2025-02-29", "2025-03-02"],
    ["2025-01-02", "2025-01-01"],
  ])
    assert.throws(() => dated(dates), /strictly increasing/);
});
test("averages track current data and the table and legend occupy separate rows", () => {
  const s = plot({
    data: [
      { q: "A", a: 20, w: 1, t: 30 },
      { q: "B", a: 80, w: 3, t: 60 },
    ],
    x: "q",
    legendPosition: "bottom",
    axisMax: 100,
    layers: [
      bars("a"),
      netLine("t", { netJoin: "step" }),
      tableRow("w"),
      averageLine({ series: "a" }),
      averageLine({ series: "a", weightBy: "w" }),
    ],
  });
  const ys = () => all(s).flatMap((m) => (m.kind === "line" && m.role === "value-line" ? [m.seg[0].y] : []));
  const [mean, weighted] = ys();
  assert.ok(mean! > weighted!);
  assert.equal(texts(compile(s)).filter((t) => t.role === "table-cell").length, 2);
  assert.equal(all(s).filter((m) => m.role === "net").length, 3);
  const weight = s.state.series.findIndex((r) => r.name === "w");
  s.state.columns[0]!.values[weight] = 3;
  assert.equal(ys()[0], ys()[1]);
  s.state.columns[0]!.values[weight] = -1;
  assert.throws(() => compile(s), /weights/);
});
test("horizontal waterfall respects signed steps, native orientation and reverse order", () => {
  if (bridge.kind !== "waterfall") throw new Error();
  for (const reverseRows of [true, false]) {
    const m = all({ kind: "waterfall", state: { ...bridge.state, reverseRows } });
    const chart = m.find((x) => x.kind === "native");
    assert.ok(chart?.kind === "native" && chart.chart.type === "bars" && chart.chart.options.type === "BarStacked");
    const bars = m.flatMap((x) => (x.kind === "rect" && x.role === "bar" ? [x.rect] : []));
    assert.equal(bars[0]!.top > bars[2]!.top, reverseRows);
    assert.ok(bars[1]!.left < bars[0]!.left);
    assert.ok(m.some((x) => x.role === "difference"));
  }
});
test("unit Mekko uses widths for weighted averages and traces each step of its ridge", () => {
  const m = all({
    kind: "mekko",
    state: {
      axis: "unit",
      ridge: true,
      gridlines: true,
      average: "weighted",
      axisMax: 100,
      series: [{ name: "X", color: "#00aa33" }],
      columns: [
        { label: "A", values: [10], width: 1 },
        { label: "B", values: [30], width: 3 },
      ],
    },
  });
  const ridge = m.find((x) => x.role === "ridge"),
    avg = m.find((x) => x.role === "average");
  assert.ok(ridge?.kind === "path" && avg?.kind === "line");
  assert.equal(ridge.points.length, 4);
  assert.ok(Math.abs(avg.seg[0].y - (ridge.points[0]!.y + 3 * ridge.points[2]!.y) / 4) < 1e-6);
  assert.ok(m.some((x) => x.role === "grid"));
});
test("new layouts and recipes can be reopened, redrawn and saved with Office.js", async () => {
  const specs = [
    heatmap(matrix),
    bump(matrix),
    smallMultiples(matrix),
    boxPlot({ rows: matrix.rows }),
    treemap({ items }),
    funnel({ items }),
    bridge,
    dumbbell({ data: pairs }),
    slopegraph({ data: pairs }),
    pareto({ data: items }),
  ];
  const deck = await PowerPointPresentation.create();
  for (const [slide, s] of specs.entries()) {
    deck.slides.add();
    await insertChart(deck, s, { slide, grouped: true, width: 600, height: 320 });
  }
  const reopened = await PowerPointPresentation.fromBytes(await deck.toBytes());
  const records = readCharts(reopened).sort((a, b) => a.slide - b.slide);
  assert.deepEqual(
    records.map((s) => s.kind),
    specs.map((s) => s.kind),
  );
  for (const c of records) await updateChart(reopened, c.id, { fontSize: 12 });
  const edited = readCharts(await PowerPointPresentation.fromBytes(await reopened.toBytes()));
  assert.equal(edited.length, specs.length);
  assert.ok(edited.every((s) => s.state.fontSize === 12));
});
