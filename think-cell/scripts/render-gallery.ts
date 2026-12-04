import "./harness/license.ts";
import { mkdirSync, writeFileSync } from "node:fs";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { ThinkCellDeck } from "../src/core/index.ts";

/** think-cell's chart gallery samples, placed where think-cell puts them, for side-by-side review with its exports. */
const ACCENT = ["#156082", "#E97132", "#196B24"];
const BOX = { left: 264, top: 109, width: 251, height: 273 };
const s3 = [
  { name: "Series 1", color: ACCENT[0]! },
  { name: "Series 2", color: ACCENT[1]! },
  { name: "Series 3", color: ACCENT[2]! },
];
const cols = [
  { label: "2024", values: [4, 5, 15] },
  { label: "2025", values: [5, 4, 22] },
  { label: "2026", values: [4, 7, 35] },
];
const none = { cagrArrows: [], diffArrows: [] };

const out = process.argv[2] ?? "out/gallery";
mkdirSync(out, { recursive: true });
const deck = await ThinkCellDeck.create({ palette: "slate" });
const slides: [string, (s: ReturnType<typeof deck.addSlide>) => Promise<unknown>][] = [
  [
    "01 Build-Up Waterfall",
    (s) =>
      s.addWaterfall(
        {
          series: [{ name: "Series 1", color: ACCENT[0]! }],
          totalColor: ACCENT[0]!,
          columns: [
            { label: "Label", kind: "step", values: [4] },
            { label: "Label ", kind: "step", values: [3] },
            { label: "Label  ", kind: "total" },
          ],
          arrows: [],
        },
        BOX,
      ),
  ],
  [
    "02 Stacked Column",
    (s) =>
      s.addStackedColumn({ series: s3, columns: cols, legendPosition: "series", ...none }, BOX),
  ],
  [
    "03 100 Percent Column",
    (s) =>
      s.addStackedColumn(
        { series: s3, columns: cols, layout: "100%", legendPosition: "series", ...none },
        BOX,
      ),
  ],
  [
    "04 Clustered Column",
    (s) =>
      s.addStackedColumn(
        {
          series: s3.slice(0, 2),
          columns: [
            { label: "2024", values: [4, 2] },
            { label: "2025", values: [5, 3] },
            { label: "2026", values: [7, 5] },
          ],
          layout: "clustered",
          ...none,
        },
        BOX,
      ),
  ],
  [
    "07 Combination",
    (s) =>
      s.addStackedColumn(
        {
          series: [
            { ...s3[0]!, type: "line" },
            { ...s3[1]!, color: ACCENT[0]! },
            { ...s3[2]!, color: ACCENT[1]! },
          ],
          columns: [
            { label: "2024", values: [3, 5, 15] },
            { label: "2025", values: [5, 4, 22] },
            { label: "2026", values: [4, 7, 35] },
          ],
          ...none,
        },
        BOX,
      ),
  ],
  [
    "07b Combination secondary",
    (s) =>
      s.addStackedColumn(
        {
          series: [
            { ...s3[0]!, color: ACCENT[0]! },
            { ...s3[1]!, color: ACCENT[1]! },
            { ...s3[2]!, type: "line", axis: "secondary" },
          ],
          columns: [
            { label: "2024", values: [3, 5, 0.3] },
            { label: "2025", values: [5, 4, 0.4] },
            { label: "2026", values: [4, 7, 0.35] },
          ],
          ...none,
        },
        BOX,
      ),
  ],
  [
    "02b Stacked arrows",
    (s) =>
      s.addStackedColumn(
        {
          series: s3,
          columns: cols,
          legendPosition: "series",
          cagrArrows: [{ from: "2024", to: "2026" }],
          diffArrows: [],
        },
        BOX,
      ),
  ],
  [
    "01b Waterfall arrows",
    (s) =>
      s.addWaterfall(
        {
          series: [{ name: "Series 1", color: ACCENT[0]! }],
          totalColor: ACCENT[0]!,
          columns: [
            { label: "A", kind: "step", values: [4] },
            { label: "B", kind: "step", values: [3] },
            { label: "C", kind: "total" },
            { label: "D", kind: "step", values: [-3] },
            { label: "E", kind: "total" },
          ],
          arrows: [
            { from: "C", to: "E", mode: "percent" },
            { from: "A", to: "E", mode: "percent", kind: "total" },
          ],
        },
        BOX,
      ),
  ],
  [
    "08b Line uneven years",
    (s) =>
      s.addStackedColumn(
        {
          series: [{ ...s3[0]!, type: "line", marker: "circle" }],
          columns: [
            { label: "2020", values: [4] },
            { label: "2022", values: [5] },
            { label: "2023", values: [3] },
            { label: "2030", values: [6] },
          ],
          legendPosition: "series",
          ...none,
        },
        BOX,
      ),
  ],
  [
    "08 Line",
    (s) =>
      s.addStackedColumn(
        {
          series: [
            { ...s3[0]!, type: "line" },
            { ...s3[1]!, type: "line" },
          ],
          columns: [
            { label: "2024", values: [4, 5] },
            { label: "2025", values: [5.2, 2.4] },
            { label: "2026", values: [3, 2] },
          ],
          legendPosition: "series",
          ...none,
        },
        BOX,
      ),
  ],
  [
    "08b Line gap",
    (s) =>
      s.addStackedColumn(
        {
          series: [
            { ...s3[0]!, type: "line" },
            { ...s3[1]!, type: "line" },
          ],
          columns: [
            { label: "2024", values: [4, 5] },
            { label: "2025", values: [null, 2.4] },
            { label: "2026", values: [3, 2] },
          ],
          legendPosition: "series",
          ...none,
        },
        BOX,
      ),
  ],
  [
    "08c Line log",
    (s) =>
      s.addStackedColumn(
        {
          series: [{ ...s3[0]!, type: "line", marker: "circle" }],
          columns: [
            { label: "2024", values: [3] },
            { label: "2025", values: [45] },
            { label: "2026", values: [820] },
          ],
          logScale: true,
          legendPosition: "series",
          ...none,
        },
        BOX,
      ),
  ],
  [
    "04b Clustered log",
    (s) =>
      s.addStackedColumn(
        {
          series: s3.slice(0, 2),
          columns: [
            { label: "2024", values: [4, 120] },
            { label: "2025", values: [30, 600] },
            { label: "2026", values: [7, 5000] },
          ],
          layout: "clustered",
          logScale: true,
          ...none,
        },
        BOX,
      ),
  ],
  [
    "09 Stacked Area",
    (s) =>
      s.addStackedColumn(
        {
          area: true,
          series: s3.slice(0, 2),
          columns: [
            { label: "2024", values: [4, 5] },
            { label: "2025", values: [5.2, 2.4] },
            { label: "2026", values: [3, 2] },
          ],
          legendPosition: "series",
          valueAxis: true,
          ...none,
        },
        BOX,
      ),
  ],
  [
    "11 Mekko Unit Axis",
    (s) =>
      s.addMekko(
        {
          axis: "unit",
          series: s3,
          columns: [
            { label: "Label", values: [98, 31, 21], width: 5 },
            { label: "Label ", values: [64, 32, 24], width: 7.5 },
            { label: "Label  ", values: [69, 59, 32], width: 2 },
          ],
        },
        BOX,
      ),
  ],
  [
    "12 Pie",
    (s) =>
      s.addPie(
        {
          slices: [
            { label: "Series 1", value: 57 },
            { label: "Series 2", value: 24 },
            { label: "Series 3", value: 19 },
          ],
          colors: ACCENT,
          holePct: 0,
        },
        BOX,
      ),
  ],
  [
    "12b Pie pulled",
    (s) =>
      s.addPie(
        {
          slices: [
            { label: "Series 1", value: 57 },
            { label: "Series 2", value: 24 },
            { label: "Series 3", value: 19 },
          ],
          colors: ACCENT,
          holePct: 0,
          pulled: "Series 2",
        },
        BOX,
      ),
  ],
  [
    "13 Doughnut",
    (s) =>
      s.addPie(
        {
          slices: [
            { label: "Series 1", value: 57 },
            { label: "Series 2", value: 24 },
            { label: "Series 3", value: 19 },
          ],
          colors: ACCENT,
          holePct: 50,
        },
        BOX,
      ),
  ],
  [
    "15 Bubble",
    (s) =>
      s.addBubbleMatrix(
        {
          xAxisTitle: "",
          yAxisTitle: "",
          quadrants: {},
          groups: [{ name: "Series 1", color: ACCENT[0]! }],
          points: [
            { label: "Label", x: 1, y: 1, size: 1, group: "Series 1" },
            { label: "Label ", x: 2, y: 3, size: 4, group: "Series 1" },
            { label: "Label  ", x: 3, y: 2, size: 10, group: "Series 1" },
          ],
        },
        BOX,
      ),
  ],
  [
    "15b Bubble Trendline",
    (s) =>
      s.addBubbleMatrix(
        {
          xAxisTitle: "",
          yAxisTitle: "",
          quadrants: {},
          trendline: true,
          groups: [{ name: "Series 1", color: ACCENT[0]! }],
          points: [
            { label: "A", x: 1, y: 1, size: 1, group: "Series 1" },
            { label: "B", x: 2, y: 3, size: 4, group: "Series 1" },
            { label: "C", x: 3, y: 2, size: 10, group: "Series 1" },
            { label: "D", x: 4, y: 4, size: 3, group: "Series 1" },
          ],
        },
        BOX,
      ),
  ],
  [
    "16 Gantt Timeline",
    (s) =>
      s.addGantt(
        {
          rangeStart: "2026-12-01",
          rangeEnd: "2027-02-28",
          today: "2026-12-15",
          todayLabel: "",
          showOwner: false,
          showHarveyBalls: false,
          rows: [
            { workstream: "", task: "Label", kind: "bar", start: "2026-12-07", end: "2026-12-28" },
            { workstream: "", task: "Label", kind: "bar", start: "2027-01-11", end: "2027-01-11" },
            { workstream: "", task: "Label", kind: "milestone", start: "2027-02-01" },
          ],
        },
        { left: 110, top: 150, width: 740, height: 300 },
      ),
  ],
  [
    "21 Process flow",
    (s) =>
      s.addProcessFlow(
        {
          steps: [
            { label: "Diagnose" },
            { label: "Design" },
            { label: "Pilot" },
            { label: "Roll out" },
          ],
          current: "Design",
        },
        { left: 40, top: 60, width: 880, height: 420 },
      ),
  ],
  [
    "22 Agenda",
    (s) =>
      s.addAgenda(
        {
          chapters: [
            { title: "Scope", level: 0 },
            { title: "Results", level: 0 },
            { title: "Details", level: 1 },
            { title: "Next steps", level: 0 },
          ],
          current: "Results",
        },
        { left: 300, top: 150, width: 360, height: 300 },
      ),
  ],
  [
    "20 Table",
    (s) =>
      s.addTable(
        {
          columns: [
            { header: "Player", kind: "text" },
            { header: "Revenue", kind: "bar" },
            { header: "Growth", kind: "number", suffix: "%", decimals: 1 },
            { header: "Maturity", kind: "auto" },
            { header: "Advisory", kind: "check" },
          ],
          rows: [
            ["Allfunds", 612, 8.4, 4, 1],
            ["Fineco", 401, 11.2, 3, 2],
            ["Azimut", 289, 3.7, 2, 0],
            ["Moltiply", 214, 14.6, 1, 1],
          ],
        },
        { left: 60, top: 80, width: 840, height: 380 },
      ),
  ],
  [
    "17 Stacked Bar",
    (s) =>
      s.addStackedColumn(
        {
          orientation: "bar",
          series: s3,
          columns: [
            { label: "Label", values: [15, 5, 4] },
            { label: "Label ", values: [22, 4, 5] },
            { label: "Label  ", values: [35, 7, 4] },
          ],
          ...none,
        },
        BOX,
      ),
  ],
];
const only = process.argv[3];
for (const [name, build] of slides) {
  if (only && !name.includes(only)) continue;
  const s = deck.addSlide({ title: "" });
  try {
    await build(s);
  } catch (e) {
    console.error(name, e);
  }
}
const bytes = await deck.toBytes();
writeFileSync(`${out}/gallery.pptx`, bytes);
const pres = await PowerPointPresentation.fromBytes(bytes);
const names = slides.map((x) => x[0]).filter((n) => !only || n.includes(only));
for (const p of await pres.toPng({ scale: 1.5 }))
  writeFileSync(`${out}/${names[p.page]}.png`, p.png);
console.log("ok", names.length);
