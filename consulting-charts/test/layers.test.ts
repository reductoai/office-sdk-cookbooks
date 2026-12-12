import "./support/license.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  plot,
  bars,
  area,
  line,
  points,
  callout,
  differenceArrow,
  referenceLine,
  layer,
  compile,
  renderSvg,
  validateChartSpec,
} from "../src/core/library.ts";
import { insertChart, readCharts } from "../src/core/insert.ts";
import { flatten, type Pt } from "../src/core/chart/index.ts";

const actual = [
  { year: 2024, sales: 10 },
  { year: 2025, sales: 14 },
];
const forecast = [
  { x: 2025, y: 18 },
  { x: 2026, y: 24 },
];
const joined = plot({
  layers: [
    bars(actual, { x: "year", y: "sales" }),
    line(forecast, { name: "Plan", marker: "circle" }),
    referenceLine(12, { label: "Floor" }),
    referenceLine(30, { label: "Stretch", extend: true }),
    callout(2026, "Plan", "Launch"),
    differenceArrow(2024, 2025),
  ],
});

test("independent series join by category, leave gaps, and round trip through Office", async () => {
  assert.deepEqual(joined.state.columns, [
    { label: "2024", values: [10, null] },
    { label: "2025", values: [14, 18] },
    { label: "2026", values: [null, 24] },
  ]);
  assert.equal(validateChartSpec(joined).ok, true);
  const scene = compile(JSON.parse(JSON.stringify(joined)));
  const marks = flatten(scene.marks);
  const point = marks.find((m) => m.role === "callout-point");
  assert.ok(point?.kind === "disc");
  assert.ok(marks.some((m) => m.kind === "marker" && m.at.x === point.disc.x && m.at.y === point.disc.y));
  const svg = renderSvg(scene);
  for (const label of ["Launch", "Stretch", "Floor"]) assert.ok(svg.includes(label), label);
  const deck = await PowerPointPresentation.create();
  await insertChart(deck, joined, { grouped: true });
  const reopened = await PowerPointPresentation.fromBytes(await deck.toBytes());
  const state = readCharts(reopened)[0]!.state;
  assert.deepEqual(state.callouts, JSON.parse(JSON.stringify(joined.state.callouts)));
  assert.deepEqual(compile({ kind: "stackedColumn", state }), scene);
});

test("a custom series reserves space, extends two scales and exposes anchors before annotations", () => {
  for (const base of [bars("sales"), line("sales"), area("sales")]) {
    let end: Pt | undefined;
    const chart = plot({
      data: actual,
      x: "year",
      layers: [
        callout(2025, "Goal", "Goal reached"),
        base,
        referenceLine(65, { axis: "secondary", label: "Minimum" }),
        layer({
          domains: { primary: [-40, 80], secondary: [50, 95] },
          guides: [{ side: "top", size: () => 30 }],
          layout({ plot, slots, scale, point, anchor }) {
            assert.ok(plot.top >= 30 && slots[0]?.height === 30);
            assert.ok(scale().max >= 80 && scale().min <= -40);
            assert.ok(scale("secondary").max >= 95);
            const start = point("2024", 50, "secondary");
            end = point("2025", 70, "secondary");
            assert.equal(start.x, anchor("2024", "sales")?.x);
            return {
              marks: [{ kind: "line", role: "goal", seg: [start, end], stroke: { weight: 1, color: "#226688" } }],
              anchors: [{ category: "2025", series: "Goal", at: end }],
            };
          },
        }),
      ],
    });
    const scene = compile(chart);
    assert.ok(end);
    assert.ok(scene.marks.some((m) => m.kind === "disc" && m.disc.x === end!.x && m.disc.y === end!.y));
    assert.match(renderSvg(scene), /Goal reached/);
  }
});

test("mixed shared and per-layer data align horizontally without mutating input", () => {
  const extra = [
    { x: 2025, y: 7 },
    { x: 2024, y: 8 },
  ];
  const spec = plot({
    data: actual,
    x: "year",
    orientation: "bar",
    layers: [bars("sales"), points(extra, { name: "target" }), referenceLine(4), referenceLine(12)],
  });
  assert.deepEqual(
    spec.state.columns.map((c) => c.values),
    [
      [10, 8],
      [14, 7],
    ],
  );
  assert.equal(extra[0]!.x, 2025);
  const rules = compile(spec).marks.filter((m) => m.role === "value-line");
  assert.ok(rules.length >= 2 && rules.every((m) => m.kind === "line" && m.seg[0].x === m.seg[1].x));
});

test("ambiguous categories, nonfinite domains and missing coordinates fail explicitly", () => {
  assert.throws(() => plot({ layers: [bars([...forecast, ...forecast])] }), /Duplicate category/);
  assert.throws(
    () => compile(plot({ layers: [line(forecast), layer({ domains: { primary: [Infinity] }, layout: () => ({}) })] })),
    /domain/,
  );
  assert.throws(
    () =>
      compile(
        plot({
          layers: [
            line(forecast),
            layer({
              layout({ point }) {
                point("unknown", 3);
                return {};
              },
            }),
          ],
        }),
      ),
    /Unknown category/,
  );
});

test("independent series get distinct names and an orphaned callout is reported", () => {
  const spec = plot({ layers: [bars(forecast), line(forecast), line(forecast), callout(2024, "Line", "Previous")] });
  assert.deepEqual(
    spec.state.series.map((s) => s.name),
    ["Bars", "Line", "Line 2"],
  );
  assert.ok(compile(spec).dropped.some((d) => d.text === "Previous" && d.reason.includes("Missing callout")));
});
