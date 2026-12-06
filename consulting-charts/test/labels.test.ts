// The placer's rules as behaviour: text keeps its clearance from other text; labels of one role share one size; a
// sliver of a mark gets no label beside it; a reference line breaks under a label; a label may touch a hard line.
import assert from "node:assert/strict";
import test from "node:test";
import { type LabelSpec, breakUnder, inOrBeside, place, spread } from "../src/core/chart/labels.ts";
import { categoryAxis } from "../src/core/chart/guides.ts";
import { rectAt } from "../src/core/chart/geom.ts";
import { clearance, labelShapes, measure, textsMeet } from "../src/core/chart/text.ts";

const FS = 10;
const bounds = rectAt(0, 0, 400, 200);
const spec = (id: string, left: number, alt?: number): LabelSpec => {
  const m = measure(id, { size: FS });
  const at = (x: number, cost: number) => ({ box: rectAt(x, 50, m.width, m.height), text: m, align: "left" as const, cost });
  return { id, text: id, color: "#000", candidates: [at(left, 0), ...(alt === undefined ? [] : [at(alt, 1)])] };
};

test("labels that would abut are not both placed side by side", () => {
  const w = measure("Alpha", { size: FS }).width;
  const p = place([spec("Alpha", 10), spec("Beta", 10 + w)], [], bounds, FS);
  assert.equal(p.placed.length, 1);
  assert.equal(p.dropped.length, 1);
});

test("a label moves to keep its clearance when it has another spot", () => {
  const w = measure("Alpha", { size: FS }).width;
  const p = place([spec("Alpha", 10), spec("Beta", 10 + w, 10 + w + clearance(FS).x)], [], bounds, FS);
  assert.equal(p.placed.length, 2);
  const [a, b] = p.placed.map((q) => q.at);
  assert.ok(!textsMeet(a!.box, FS, b!.box, FS));
});

test("category labels that just fill their slots do not run together", () => {
  const texts = ["2015", "2016", "2017", "2018", "2019", "2020"];
  const w = measure("2015", { size: FS }).width;
  const plot = rectAt(0, 0, w * texts.length, 100);
  const ax = categoryAxis({
    side: "bottom",
    texts,
    slots: () => texts.map((_t, i) => [i * w, (i + 1) * w] as [number, number]),
    fontSize: FS,
    role: "category-label",
  });
  const boxes = ax.specs(plot).flatMap((s) => s.candidates.map((c) => ({ box: c.box, size: c.text.size })));
  for (const [i, a] of boxes.entries())
    for (const b of boxes.slice(i + 1)) assert.ok(!textsMeet(a.box, a.size, b.box, b.size), "two category labels too close");
});

test("an edge category label overhangs the plot rather than crowding its neighbour", () => {
  const texts = ["2018", "2019", "2020"];
  const pitch = measure("2018", { size: FS }).width + 2 * clearance(FS).x;
  const plot = rectAt(0, 0, pitch * 2, 100);
  const ax = categoryAxis({
    side: "bottom",
    texts,
    slots: () => texts.map((_t, i) => [(i - 0.5) * pitch, (i + 0.5) * pitch] as [number, number]),
    fontSize: FS,
    role: "category-label",
  });
  const boxes = ax.specs(plot).flatMap((s) => s.candidates.map((c) => c.box));
  assert.equal(boxes.length, 3);
  for (const [i, a] of boxes.entries()) for (const b of boxes.slice(i + 1)) assert.ok(!textsMeet(a, FS, b, FS));
  assert.ok(ax.guide.overhang!(plot)[0] > 0, "the plot is inset by the first label's overhang");
});

test("when one label of a role must shrink to fit its slot, the whole role shrinks", () => {
  // Each label fits a box: "Wide" only at a smaller step of the ladder.
  const slot = (id: string, left: number, width: number): LabelSpec => ({
    id, text: id, role: "value", color: "#000",
    candidates: labelShapes(id, { size: FS }).filter((m) => m.lines.length === 1 && m.width <= width).map((m) => ({ box: rectAt(left, 50, m.width, m.height), text: m, align: "left" as const, cost: 0 })),
  });
  const narrow = measure("Wider label", { size: FS * 0.8 }).width;
  const p = place([slot("Short", 10, 200), slot("Wider label", 250, narrow)], [], bounds, FS);
  assert.equal(p.placed.length, 2);
  assert.equal(new Set(p.placed.map((q) => q.at.text.size)).size, 1);
});

test("a rect thinner than a hairline gets no label beside it", () => {
  const shapes = labelShapes("€0tn", { size: FS });
  assert.deepEqual(inOrBeside(rectAt(10, 50, 80, 0.3), shapes, FS, ["left", "right"]), []);
  assert.ok(inOrBeside(rectAt(10, 50, 80, 4), shapes, FS, ["left", "right"]).length > 0);
});

test("a label beside a short rect stays level with it", () => {
  const r = rectAt(10, 50, 80, 2);
  for (const c of inOrBeside(r, labelShapes("€6tn", { size: FS }), FS, ["left", "right"]))
    assert.ok(c.box.top < r.top + r.height && c.box.top + c.box.height > r.top, "box overlaps the rect's span");
});

test("a reference line breaks where a label crosses it", () => {
  const s = spec("Label", 100);
  const box = s.candidates[0]!.box;
  const x = box.left + box.width / 2;
  const ref = { kind: "line" as const, role: "value-line", seg: [{ x, y: 0 }, { x, y: 200 }] as [any, any], stroke: { color: "#000", weight: 1 }, breaks: true };
  const p = place([s], [ref], bounds, FS);
  const out = breakUnder([ref], p);
  assert.equal(out.length, 2);
  for (const m of out) if (m.kind === "line") assert.ok(Math.max(m.seg[0].y, m.seg[1].y) <= box.top || Math.min(m.seg[0].y, m.seg[1].y) >= box.top + box.height);
});

test("a label that only touches a hard line is placed", () => {
  const s = spec("Label", 100);
  const y = s.candidates[0]!.box.top + s.candidates[0]!.box.height;
  const base = { kind: "line" as const, role: "baseline", obstacle: "hard" as const, seg: [{ x: 0, y }, { x: 400, y }] as [any, any], stroke: { color: "#000", weight: 1 } };
  assert.equal(place([s], [base], bounds, FS).placed.length, 1);
});

test("stacked rows keep the full gap between them, and narrow it only to fit", () => {
  const rows = () => [0, 1, 2].map((i) => ({ y: 50 + i, h: 20 }));
  const roomy = rows();
  spread(roomy, 5, 0, 200, 1);
  assert.equal(roomy[1]!.y - roomy[0]!.y, 25);
  const tight = rows();
  spread(tight, 5, 0, 64, 1);
  assert.equal(tight[1]!.y - tight[0]!.y, 22);
  assert.ok(tight[0]!.y - 10 >= 0 && tight[2]!.y + 10 <= 64);
});
