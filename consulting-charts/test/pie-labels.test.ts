import assert from "node:assert/strict";
import { test } from "node:test";
import { centre, texts } from "../src/core/chart/index.ts";
import { DEFAULT_PIE, pieFrame, pieScene, placeSlices } from "../src/core/components/pie.ts";

const three = {
  ...DEFAULT_PIE,
  holePct: 0,
  title: undefined,
  slices: [
    { label: "Series 1", value: 57 },
    { label: "Series 2", value: 24 },
    { label: "Series 3", value: 19 },
  ],
};
const textOf = (scene: ReturnType<typeof pieScene>, t: string) => texts(scene).find((m) => m.lines.join(" ") === t)!;
const leaders = (scene: ReturnType<typeof pieScene>) => scene.marks.filter((m) => m.role === "leader");

test("roomy slices: values on their slices near the rim, names just off the rim with no leaders", () => {
  const scene = pieScene(three);
  const f = pieFrame(three);
  assert.equal(leaders(scene).length, 0);
  for (const s of placeSlices(three)) {
    const v = centre(textOf(scene, `${Math.round(s.share * 100)}%`).box);
    const d = Math.hypot(v.x - f.center.x, v.y - f.center.y);
    assert.ok(d > f.radius / 2 && d < f.radius, `${s.label} value at ${(d / f.radius).toFixed(2)} r`);
    const n = centre(textOf(scene, s.label).box);
    const a = (s.from + s.to) / 2;
    // The name stands out along its slice's bisector.
    assert.ok((n.x - f.center.x) * Math.sin(a) - (n.y - f.center.y) * Math.cos(a) > f.radius, s.label);
  }
});

test("thin slices together: names step out on leaders that start at their own slice's rim", () => {
  const state = {
    ...three,
    slices: [
      { label: "Big", value: 90 },
      ...["Alpha", "Beta", "Gamma", "Delta", "Epsilon"].map((label) => ({ label, value: 2 })),
    ],
  };
  const scene = pieScene(state);
  const f = pieFrame(state);
  assert.ok(leaders(scene).length > 0);
  for (const l of leaders(scene)) {
    if (l.kind !== "line") continue;
    const r = Math.hypot(l.seg[0].x - f.center.x, l.seg[0].y - f.center.y);
    assert.ok(Math.abs(r - f.radius) < 1, `leader starts ${r - f.radius} off the rim`);
  }
  const shown = [...texts(scene).map((m) => m.lines.join(" ")), ...scene.dropped.map((d) => d.text)];
  for (const s of state.slices) assert.ok(shown.some((t) => t.startsWith(s.label)), s.label);
});

test("a doughnut's title sits in its hole; a legend replaces the names", () => {
  const scene = pieScene({ ...DEFAULT_PIE, categories: "legend" });
  const f = pieFrame({ ...DEFAULT_PIE, categories: "legend" });
  const t = centre(textOf(scene, "N = 52").box);
  assert.ok(Math.hypot(t.x - f.center.x, t.y - f.center.y) < 1);
  const legend = texts(scene).filter((m) => m.role === "legend");
  assert.equal(legend.length, DEFAULT_PIE.slices.length);
  assert.ok(legend.every((m) => m.box.left > f.center.x + f.radius));
});

test("a pulled slice: the pie gives up radius rather than drop a name", () => {
  for (const pulled of DEFAULT_PIE.slices.map((s) => s.label)) {
    const s = pieScene({ ...DEFAULT_PIE, pulled });
    assert.deepEqual(s.dropped.map((d) => d.text), [], pulled);
    assert.ok(pieFrame({ ...DEFAULT_PIE, pulled }).radius >= pieFrame({ ...DEFAULT_PIE, pulled }).floor);
  }
});
