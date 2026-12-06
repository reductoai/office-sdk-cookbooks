import assert from "node:assert/strict";
import { test } from "node:test";
import { lineWidth, measure } from "../src/core/chart/text.ts";
import { textMark } from "../src/core/chart/guides.ts";

const style = { size: 12, inline: true };

test("inline bold measures bold words with the bold widths and drops the markers", () => {
  const plain = lineWidth("one two three", { size: 12 });
  const mixed = lineWidth("one **two** three", style);
  const bold = lineWidth("two", { size: 12, bold: true }) - lineWidth("two", { size: 12 });
  assert.ok(Math.abs(mixed - plain - bold) < 1e-9);
  // Without `inline` the stars are just characters.
  assert.ok(lineWidth("one **two** three", { size: 12 }) > mixed);
});

test("mixed runs wrap at word breaks and keep their weights on each line", () => {
  const m = measure("alpha **beta gamma delta** epsilon", style, lineWidth("alpha beta gamma", { size: 12, bold: true }));
  assert.deepEqual(m.lines, ["alpha beta gamma", "delta epsilon"]);
  assert.deepEqual(m.runs, [
    [{ text: "alpha ", bold: false }, { text: "beta gamma", bold: true }],
    [{ text: "delta", bold: true }, { text: " epsilon", bold: false }],
  ]);
  for (const [i, line] of m.runs!.entries()) assert.equal(line.map((r) => r.text).join(""), m.lines[i]);
  assert.ok(m.width <= lineWidth("alpha beta gamma", { size: 12, bold: true }) + 1e-9);
});

test("a bold stretch inside a word and line breaks", () => {
  const m = measure("re**use**d\nnext **line**", style);
  assert.deepEqual(m.lines, ["reused", "next line"]);
  assert.deepEqual(m.runs![0], [{ text: "re", bold: false }, { text: "use", bold: true }, { text: "d", bold: false }]);
});

test("text marks carry the runs to the emitter", () => {
  const m = measure("a **b**", style);
  const t = textMark(m, { x: 0, y: 0 }, 0, 0, { color: "#000000" }, "cell");
  assert.deepEqual(t.runs, m.runs);
  assert.equal(textMark(measure("plain", { size: 12 }), { x: 0, y: 0 }, 0, 0, { color: "#000000" }, "cell").runs, undefined);
});
