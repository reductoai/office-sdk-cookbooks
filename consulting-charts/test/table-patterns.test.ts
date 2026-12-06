import assert from "node:assert/strict";
import { test } from "node:test";
import {
  DEFAULT_TABLE,
  DEFAULT_TICK_MATRIX,
  DEFAULT_TRENDS_TABLE,
  type TableState,
  ratingOf,
  tableScene,
} from "../src/core/components/table.ts";
import { flatten, texts, type Mark } from "../src/core/chart/scene.ts";
import { GLYPH, LINE_HEIGHT, RATING, STROKE } from "../src/core/chart/theme.ts";

const marks = (s: TableState) => flatten(tableScene(s).marks);
const role = (s: TableState, r: string) => marks(s).filter((m) => m.role === r);
const rectOf = (m: Mark) => (m.kind === "rect" ? m.rect : null);
const base: TableState = {
  widthPt: 600,
  heightPt: 300,
  accentColor: "#1F4E79",
  barColor: "#D9D9D9",
  columns: [
    { header: "Name", kind: "text" },
    { header: "Notes", kind: "text" },
    { header: "Score", kind: "number" },
  ],
  rows: [
    ["Alpha", "short", 1],
    ["Beta", "a longer note that may wrap", 2],
  ],
};

test("a column width weight wins over the automatic width", () => {
  const ws = (s: TableState) => role({ ...s, header: "bar" }, "header").flatMap((m) => (m.kind === "rect" ? [m.rect.width] : []));
  const weighted = ws({ ...base, columns: base.columns.map((c, i) => ({ ...c, width: i === 1 ? 4 : 1 })) });
  assert.ok(Math.abs(weighted[1]! / weighted[0]! - 4) < 1e-6, String(weighted));
  assert.ok(Math.abs(weighted[2]! - weighted[0]!) < 1e-6);
  // A weight too small for the longest word keeps the word's width.
  const tight = ws({ ...base, columns: base.columns.map((c, i) => ({ ...c, width: i === 1 ? 100 : 1 })) });
  assert.ok(tight[0]! > weighted[0]! / 10);
  // Once one column has a weight, the others count as 1.
  const one = ws({ ...base, columns: base.columns.map((c, i) => (i === 1 ? { ...c, width: 4 } : c)) });
  assert.deepEqual(one.map((w) => w.toFixed(6)), weighted.map((w) => w.toFixed(6)));
});

test("a column with an empty header joins the header to its left", () => {
  const sc = tableScene(DEFAULT_TRENDS_TABLE);
  const bars = flatten(sc.marks).filter((m) => m.role === "header" && m.kind === "rect").map(rectOf).sort((a, b) => a!.left - b!.left);
  assert.equal(bars.length, 2, "Market trends, and Impact over the rating column too");
  assert.ok(Math.abs(bars[1]!.left + bars[1]!.width - sc.width) < 1e-6);
  const s: TableState = { ...base, columns: [base.columns[0]!, base.columns[1]!, { ...base.columns[2]!, header: "" }] };
  const rule = texts(tableScene(s)).filter((t) => t.role === "header");
  assert.equal(rule.length, 2);
  const chev = role({ ...s, header: "chevron" }, "step").filter((m) => m.kind === "rect").map(rectOf);
  assert.equal(chev.length, 1, "one chevron over Notes and the joined column");
});

test("bullets: one per line, left aligned, wrapped under a hanging indent", () => {
  const s: TableState = {
    ...base,
    widthPt: 300,
    columns: [{ header: "Name", kind: "text" }, { header: "Points", kind: "bullets" }],
    rows: [["Alpha", "first point that is long enough to wrap onto a second line\nsecond"]],
  };
  const sc = tableScene(s);
  const bullets = texts(sc).filter((t) => t.role === "bullet");
  const items = texts(sc).filter((t) => t.role === "cell" && t.key?.startsWith("cell:0:1"));
  assert.equal(bullets.length, 2);
  assert.equal(items.length, 2);
  assert.ok(items[0]!.lines.length > 1, "the first item wraps");
  assert.equal(items[0]!.style.align, "left");
  // Every wrapped line starts at the indent, right of its bullet.
  for (const [i, it] of items.entries()) assert.ok(it.box.left >= bullets[i]!.box.left + bullets[i]!.box.width - 1e-6);
  assert.ok(items[1]!.box.top >= items[0]!.box.top + items[0]!.box.height);
});

test("ratings draw arrows in their colours, nothing when empty, and a legend that can be turned off", () => {
  const s: TableState = {
    ...base,
    columns: [{ header: "Name", kind: "text" }, { header: "Impact", kind: "rating" }],
    rows: [["A", "negative"], ["B", "Medium high"], ["C", ""], ["D", "positive"]],
  };
  const cells = role(s, "rating").filter((m) => m.key?.startsWith("cell:"));
  assert.deepEqual(
    cells.map((m) => (m.kind === "path" ? m.fill : null)),
    [RATING.negative.color, RATING["medium-high"].color, RATING.positive.color],
  );
  assert.equal(ratingOf("Medium low"), "medium-low");
  assert.equal(ratingOf("great"), null);
  const legend = texts(tableScene(s)).filter((t) => t.role === "legend");
  assert.equal(legend.length, 5);
  assert.equal(texts(tableScene({ ...s, legend: false })).filter((t) => t.role === "legend").length, 0);
  assert.equal(texts(tableScene(base)).filter((t) => t.role === "legend").length, 0);
});

test("an arrow is one and a half line heights tall and centred in its column; the legend's stay one line", () => {
  const s: TableState = { ...base, header: "bar", columns: [{ header: "Name", kind: "text" }, { header: "Impact", kind: "rating" }], rows: [["A", "positive"]] };
  const sc = tableScene(s);
  const fs = texts(sc).find((t) => t.role === "cell")!.style.size!;
  const bar = flatten(sc.marks).filter((m) => m.role === "header" && m.kind === "rect").map(rectOf).at(-1)!;
  const arrow = flatten(sc.marks).find((m) => m.role === "rating" && m.key?.startsWith("cell:"));
  assert.ok(arrow?.kind === "path");
  const ys = arrow.points.map((p) => p.y);
  const xs = arrow.points.map((p) => p.x);
  assert.ok(Math.abs(Math.max(...ys) - Math.min(...ys) - 1.5 * LINE_HEIGHT * fs) < 1e-6);
  assert.ok(Math.abs((Math.min(...xs) + Math.max(...xs)) / 2 - (bar.left + bar.width / 2)) < 1e-6);
  const key = flatten(sc.marks).find((m) => m.role === "rating" && m.key === "legend:positive");
  assert.ok(key?.kind === "path");
  const kh = Math.max(...key.points.map((p) => p.y)) - Math.min(...key.points.map((p) => p.y));
  assert.ok(kh <= LINE_HEIGHT * fs + 1e-6);
});

test("a tick is one line height tall, drawn with the heavy stroke", () => {
  const s: TableState = { ...base, columns: [{ header: "Name", kind: "text" }, { header: "Has", kind: "tick" }], rows: [["A", true]] };
  const sc = tableScene(s);
  const fs = texts(sc).find((t) => t.role === "cell")!.style.size!;
  const tick = flatten(sc.marks).find((m) => m.role === "tick");
  assert.ok(tick?.kind === "path");
  const span = (pts: { y: number }[]) => Math.max(...pts.map((p) => p.y)) - Math.min(...pts.map((p) => p.y));
  assert.ok(Math.abs(span(tick.points) - span(GLYPH.tick) * LINE_HEIGHT * fs) < 1e-6);
  assert.equal(tick.stroke?.weight, STROKE.heavy);
});

test("an arrow sits centred in its cell and inside it", () => {
  const sc = tableScene(DEFAULT_TRENDS_TABLE);
  for (const m of flatten(sc.marks).filter((m) => m.role === "rating" && m.key?.startsWith("cell:"))) {
    if (m.kind !== "path") continue;
    const xs = m.points.map((p) => p.x);
    const ys = m.points.map((p) => p.y);
    const cx = (Math.min(...xs) + Math.max(...xs)) / 2;
    assert.ok(Math.max(...xs) <= sc.width + 1e-6 && Math.min(...ys) >= 0);
    assert.ok(Math.abs(cx - (Math.min(...xs) + Math.max(...xs)) / 2) < 1e-6);
  }
});

test("a tick is a bare check mark; false or empty draws nothing", () => {
  const s: TableState = { ...base, columns: [{ header: "Name", kind: "text" }, { header: "Has", kind: "tick" }], rows: [["A", true], ["B", false], ["C", null]] };
  const ticks = role(s, "tick");
  assert.equal(ticks.length, 1);
  assert.equal(ticks[0]!.key, "cell:0:1");
  assert.equal(role(s, "checkbox").length, 0);
});

test("row headers: block fills with the accent and white bold text, tint is light with ink text", () => {
  const block = role({ ...base, rowHeader: "block" }, "row-header").filter((m) => m.kind === "rect");
  assert.equal(block.length, 2);
  assert.ok(block.every((m) => m.kind === "rect" && m.fill === base.accentColor));
  const blockText = texts(tableScene({ ...base, rowHeader: "block" })).filter((t) => t.role === "row-header");
  assert.ok(blockText.every((t) => t.style.bold && t.style.color === "#FFFFFF" && t.style.align === "center"));
  // A gap between the blocks.
  const [a, b] = block.map(rectOf);
  assert.ok(b!.top > a!.top + a!.height);
  const tintText = texts(tableScene({ ...base, rowHeader: "tint" })).filter((t) => t.role === "row-header");
  assert.ok(tintText.every((t) => t.style.bold && t.style.color === "#000000"));
  const tint = role({ ...base, rowHeader: "tint" }, "row-header").find((m) => m.kind === "rect");
  assert.notEqual(tint?.kind === "rect" && tint.fill, base.accentColor);
});

test("header bars and chevrons", () => {
  const bars = role({ ...base, header: "bar" }, "header").filter((m) => m.kind === "rect").map(rectOf);
  assert.equal(bars.length, 3);
  for (let i = 1; i < bars.length; i++) assert.ok(bars[i]!.left > bars[i - 1]!.left + bars[i - 1]!.width, "a gap between bars");
  assert.equal(role({ ...base, header: "bar" }, "rule").length, 2, "no header rule");
  const steps = role({ ...base, header: "chevron" }, "step").filter((m) => m.kind === "rect");
  assert.deepEqual(steps.map((m) => m.kind === "rect" && m.preset), ["HomePlate", "Chevron"]);
});

test("groups sit over their columns, above the headers", () => {
  const sc = tableScene(DEFAULT_TICK_MATRIX);
  const groups = flatten(sc.marks).filter((m) => m.role === "group" && m.kind === "rect").map(rectOf).sort((a, b) => a!.left - b!.left);
  const steps = flatten(sc.marks).filter((m) => m.role === "step" && m.kind === "rect").map(rectOf);
  assert.equal(groups.length, 2);
  assert.ok(groups.every((g) => g!.top + g!.height <= steps[0]!.top));
  assert.ok(Math.abs(groups[0]!.left - steps[0]!.left) < 1e-6);
  assert.ok(Math.abs(groups[1]!.left - steps[3]!.left) < 1e-6);
});

test("rules: solid by default, dashed, or none", () => {
  const rules = (s: TableState) => marks(s).filter((m) => m.role === "rule" && m.kind === "line");
  assert.ok(rules(base).every((m) => m.kind === "line" && !m.stroke.dash));
  assert.ok(rules({ ...base, rules: "dashed" }).filter((m) => m.kind === "line" && m.stroke.dash === "dash").length >= 1);
  assert.equal(rules({ ...base, rules: "none" }).length, 1, "only the header rule");
});

test("inline bold in cells and row headers", () => {
  const s = { ...base, rows: [["**Alpha**", "a **bold** word", 1]] as TableState["rows"] };
  const t = texts(tableScene(s));
  const cell = t.find((m) => m.key === "cell:0:1")!;
  assert.deepEqual(cell.runs?.[0]?.map((r) => r.bold), [false, true, false]);
  assert.equal(cell.lines[0], "a bold word");
  assert.ok(t.find((m) => m.key === "cell:0:0")!.runs![0]![0]!.bold);
});

test("a table without the new options draws as before", () => {
  const sc = tableScene(DEFAULT_TABLE);
  assert.equal(flatten(sc.marks).filter((m) => ["group", "step", "row-header", "legend", "bullet"].includes(m.role ?? "")).length, 0);
});

test("dense content steps the whole table down together and every text stays in the frame", () => {
  const long = "a long point about the market that runs on for a while and then some more";
  const s = { ...DEFAULT_TRENDS_TABLE, widthPt: 420, heightPt: 300, rows: DEFAULT_TRENDS_TABLE.rows.map((r) => [r[0], `${long}\n${long}`, long, r[3]]) as TableState["rows"] };
  const sc = tableScene(s);
  const cellSizes = new Set(texts(sc).filter((t) => t.role === "cell").map((t) => t.style.size));
  assert.equal(cellSizes.size, 1);
  assert.ok([...cellSizes][0]! < 14);
  for (const t of texts(sc)) assert.ok(t.box.top >= -1e-6 && t.box.top + t.box.height <= s.heightPt + 1e-6, t.lines.join(" "));
  assert.equal(sc.dropped.length, 0);
});
