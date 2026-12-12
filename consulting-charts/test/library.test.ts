import "./support/license.ts";
import * as A from "../src/core/analytics-samples.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  plot,
  bars,
  line,
  area,
  interval,
  points,
  referenceLine,
  annotate,
  differenceArrow,
  compile,
  renderSvg,
  validateChartSpec,
  type ChartSpec,
} from "../src/core/library.ts";
import { insertChart, readCharts } from "../src/core/insert.ts";
import { flatten, measure, beside } from "../src/core/chart/index.ts";

const data = [
  { quarter: "Q1", east: 21, west: 14, margin: 18 },
  { quarter: "Q2", east: 25, west: 16, margin: 21 },
  { quarter: "Q3", east: 28, west: 20, margin: 24 },
];
const combo = plot({
  data,
  x: "quarter",
  secondaryUnit: { suffix: "%" },
  layers: [bars("east"), bars("west"), line("margin", { axis: "secondary", marker: "circle" })],
});
const bridge = annotate(
  {
    kind: "waterfall",
    state: {
      series: [{ name: "Sales", color: "#224466" }],
      columns: [
        { label: "Start", kind: "step", values: [40] },
        { label: "Gain", kind: "step", values: [15] },
        { label: "End", kind: "total" },
      ],
    },
  },
  referenceLine(30),
  differenceArrow("Start", "End"),
);

test("a layered spec round trips through JSON and native PowerPoint chart tags", async () => {
  const scene = compile(JSON.parse(JSON.stringify(combo)), { width: 600, height: 320 });
  assert.equal(scene.width, 600);
  assert.equal(scene.height, 320);
  const native = scene.marks.find((m) => m.kind === "native")!;
  assert.ok(native.chart.type === "bars");
  assert.equal(native.chart.options.lines?.[0]?.secondary, true);
  assert.equal(flatten(scene.marks).filter((m) => m.role === "bar").length, 6);
  const deck = await PowerPointPresentation.create();
  await insertChart(deck, combo, { width: 600, height: 320 });
  const chart = readCharts(deck)[0]!;
  assert.deepEqual(chart.state.columns, combo.state.columns);
  assert.equal(chart.state.widthPt, scene.width);
  assert.deepEqual(compile({ kind: "stackedColumn", state: chart.state }), scene);
});

test("horizontal intervals and estimates share a category scale", () => {
  const scene = compile(
    plot({
      data,
      x: "quarter",
      orientation: "bar",
      layers: [interval("west", "east", { weight: 12 }), points("margin")],
    }),
  );
  const markers = scene.marks.filter((m) => m.kind === "marker");
  const ranges = scene.marks.filter((m) => m.kind === "rect" && m.role === "error-bar");
  assert.equal(ranges.length, 3);
  assert.equal(markers.length, 3);
  assert.ok(scene.marks.indexOf(markers[0]!) > scene.marks.indexOf(ranges.at(-1)!));
  for (const [i, mark] of markers.entries()) {
    const range = ranges[i]!;
    assert.ok(range.kind === "rect");
    const r = range.rect;
    assert.equal(mark.at.y, r.top + r.height / 2);
    assert.ok(mark.at.x > r.left && mark.at.x < r.left + r.width);
  }
});

test("overlays reserve a guide and submit labels before placement across chart families", () => {
  for (const spec of [
    combo,
    bridge,
    plot({ data, x: "quarter", layers: [line("east")] }),
    plot({ data, x: "quarter", layers: [area("east")] }),
  ]) {
    let calls = 0;
    const scene = compile(spec, {
      overlays: [
        {
          guides: [{ side: "top", size: () => 40 }],
          layout({ anchor, slots, plot, fontSize }) {
            calls++;
            const end = spec.kind === "waterfall" ? anchor("End") : anchor("Q3", "east");
            assert.ok(end);
            assert.equal(anchor("missing"), undefined);
            assert.equal(slots[0]!.height, 40);
            assert.ok(plot.top >= 40);
            return {
              marks: [{ kind: "disc", role: "highlight", disc: { ...end, r: 3 }, fill: "#113355" }],
              labels: [
                {
                  id: "note",
                  role: "note",
                  text: "Forecast",
                  color: "#113355",
                  candidates: [
                    beside(
                      { ...slots[0]!, top: 30, height: 0 },
                      measure("Forecast", { size: fontSize }),
                      "above",
                      fontSize,
                    ),
                  ],
                },
              ],
            };
          },
        },
      ],
    });
    assert.equal(calls, 1);
    assert.ok(scene.marks.some((m) => m.role === "highlight"));
    assert.match(renderSvg(scene), /Forecast/);
  }
  assert.ok(compile(bridge).marks.some((m) => m.role === "value-line"));
  assert.equal(bridge.state.arrows?.length, 1);
});

test("SVG draws native pie sectors and escapes chart strings", () => {
  const svg = renderSvg(
    compile({
      kind: "pie",
      state: {
        slices: [
          { label: "A&B", value: 10 },
          { label: "<script>", value: 20 },
        ],
        colors: ["#112233", "#abcdef"],
      },
    }),
  );
  assert.match(svg, /<path fill="#112233"/);
  assert.match(svg, /<path fill="#abcdef"/);
  assert.match(svg, /A&amp;B/);
  assert.match(svg, /&lt;script&gt;/);
  assert.doesNotMatch(svg, /NaN|Infinity|<script>/);
});

test("layer errors are local and lossy legacy combinations warn", () => {
  assert.throws(() => plot({ data, x: "quarter", layers: [area("east"), bars("west")] }), /Areas/);
  assert.throws(() => annotate(bridge, referenceLine(1)), /one reference/);
  assert.throws(() => compile(combo, { width: 0 }), /widthPt/);
  assert.throws(() => plot({ data: [{ x: "A", y: NaN }], x: "x", layers: [bars("y")] }), /row 1/);
  const spec: ChartSpec = structuredClone(combo);
  spec.state.orientation = "bar";
  spec.state.series[1]!.type = "table";
  assert.match(validateChartSpec(spec).warnings.join(" "), /table series/);
});

test("every registered kind compiles with its own scene builder", async () => {
  const C = await import("../src/core/index.ts");
  const samples = {
    stackedColumn: C.DEFAULT_STACKED_COLUMN,
    waterfall: C.DEFAULT_WATERFALL,
    mekko: C.DEFAULT_MEKKO,
    gantt: C.DEFAULT_GANTT,
    tornado: C.DEFAULT_TORNADO,
    bubble: C.DEFAULT_BUBBLE_MATRIX,
    sankey: C.DEFAULT_SANKEY,
    table: C.DEFAULT_TABLE,
    logoWall: C.DEFAULT_LOGO_WALL,
    agenda: C.DEFAULT_AGENDA,
    processFlow: C.DEFAULT_PROCESS_FLOW,
    pie: C.DEFAULT_PIE,
    heatmap: A.DEFAULT_HEATMAP,
    bump: A.DEFAULT_BUMP,
    smallMultiples: A.DEFAULT_SMALL_MULTIPLES,
    boxPlot: A.DEFAULT_BOX_PLOT,
    funnel: A.DEFAULT_FUNNEL,
    treemap: A.DEFAULT_TREEMAP,
    symbol: C.DEFAULT_HARVEY_BALL,
  } satisfies Record<ChartSpec["kind"], object>;
  for (const [kind, state] of Object.entries(samples)) {
    const scene = compile({ kind, state } as ChartSpec);
    assert.ok(scene.marks.length > 0, kind);
    assert.doesNotMatch(renderSvg(scene), /NaN|Infinity|undefined/, kind);
  }
});

test("the studio table can fit its font to the slide", () => {
  const scene = compile({
    kind: "table",
    state: { columns: [{ header: "Metric", kind: "text" }], rows: [["Revenue"]], fontSize: "fit" },
  });
  assert.match(renderSvg(scene), /Revenue/);
});

test("a single nonzero slice draws a complete ring with an open centre", () => {
  const svg = renderSvg(
    compile({
      kind: "pie",
      state: {
        rotation: 35,
        holePct: 60,
        colors: ["#123456", "#654321"],
        slices: [
          { label: "A", value: 12 },
          { label: "B", value: 0 },
        ],
      },
    }),
  );
  const boundary = svg.match(/<path fill="#123456"[^>]* d="([^"]+)"/)?.[1];
  assert.ok(boundary);
  // Each full circle needs two SVG arcs. Inner and outer boundaries wind in opposite directions.
  assert.equal(boundary.match(/A/g)?.length, 4);
  assert.doesNotMatch(svg, /<path fill="#654321"/);
});
