// Seeded variants of every chart on the kernel (a case in test/support/cases.ts with a `scene`) keep the hard
// label rules: no text on or too close to text (its clearance), no text outside the frame, no text on a foreign mark, a reason for every drop;
// and arrows never cross a bar.
import assert from "node:assert/strict";
import test from "node:test";
import { COMBO_QUARTERS, cases, reseed } from "./support/cases.ts";
import { columnScene } from "../src/core/components/column/scene.ts";
import { contains, inset, rectAt, segmentMeetsRect, shapeMeetsRect } from "../src/core/chart/geom.ts";
import { type Scene, flatten, obstacleOf, shapesOf, texts } from "../src/core/chart/scene.ts";
import { textsMeet } from "../src/core/chart/text.ts";

const RUNS = 200;
const EPS = 0.01;

function violations(scene: Scene): string[] {
  const out: string[] = [];
  const frame = rectAt(0, 0, scene.width, scene.height);
  const ts = texts(scene);
  const hard = flatten(scene.marks).filter((m) => m.kind !== "text" && obstacleOf(m) === "hard");
  // A text's bounds: its box, turned when the text is rotated.
  const bounds = (t: (typeof ts)[number]) => {
    const [s] = shapesOf(t);
    return s?.kind === "rect" ? s.rect : t.box;
  };
  ts.forEach((t, i) => {
    const name = JSON.stringify(t.lines.join(" "));
    const box = bounds(t);
    if (!contains(frame, box, EPS)) out.push(`${name} outside the frame`);
    for (const u of ts.slice(i + 1))
      if (textsMeet(box, t.style.size, bounds(u), u.style.size, EPS)) out.push(`${name} too close to ${JSON.stringify(u.lines.join(" "))}`);
    for (const m of hard)
      // Text may cover the one foreign mark it says it stands on, and only wholly inside it.
      if ((t.key === undefined || m.key !== t.key) && !(t.on !== undefined && m.key === t.on && m.kind === "rect" && contains(m.rect, box, EPS)) && shapesOf(m).some((s) => shapeMeetsRect(s, box, EPS)))
        out.push(`${name} covers ${m.role} ${m.key ?? ""}`);
  });
  // An arrow runs clear of every bar: it may touch the ends it joins, never cross a bar's inside.
  const bars = flatten(scene.marks).filter((m) => m.kind === "rect" && m.role === "bar");
  for (const a of flatten(scene.marks))
    if (a.kind === "line" && a.role.startsWith("arrow"))
      for (const b of bars)
        if (b.kind === "rect" && segmentMeetsRect(a.seg, inset(b.rect, EPS))) out.push(`${a.role} ${a.key ?? ""} crosses bar ${b.key ?? ""}`);
  const sizes = new Map<string, number>();
  for (const t of ts) {
    if (!t.role) continue;
    const s = sizes.get(t.role);
    if (s === undefined) sizes.set(t.role, t.style.size);
    else if (Math.abs(s - t.style.size) > EPS) out.push(`${t.role} labels in two sizes (${s}, ${t.style.size})`);
  }
  // A line's point label keeps off the category axis: the band its labels span.
  const cats = ts.filter((t) => t.role === "category");
  if (cats.length) {
    const [l, tp] = [Math.min(...cats.map((t) => t.box.left)), Math.min(...cats.map((t) => t.box.top))];
    const band = rectAt(l, tp, Math.max(...cats.map((t) => t.box.left + t.box.width)) - l, Math.max(...cats.map((t) => t.box.top + t.box.height)) - tp);
    for (const t of ts) if (t.role === "point-label" && shapeMeetsRect({ kind: "rect", rect: inset(band, EPS) }, t.box)) out.push(`point label ${JSON.stringify(t.lines.join(" "))} on the category axis`);
  }
  for (const d of scene.dropped) if (!d.reason) out.push(`${JSON.stringify(d.text)} dropped with no reason`);
  return out;
}

for (const c of cases.filter((c) => c.scene)) {
  test(`${c.name}: ${RUNS} seeded scenes keep the hard label rules`, () => {
    const bad: string[] = [];
    for (let i = 0; i < RUNS; i++) {
      reseed(i + 1);
      const state = i === 0 ? c.base : c.mutate(structuredClone(c.base));
      bad.push(...violations(c.scene!(state)).map((v) => `#${i} ${v}`));
    }
    assert.deepEqual(bad.slice(0, 10), []);
  });
}

test("a combination chart labels every point of a line that runs across its columns, inside a column where it must", () => {
  const scene = columnScene(COMBO_QUARTERS);
  assert.deepEqual(violations(scene), []);
  const shown = texts(scene).filter((t) => t.role === "point-label");
  assert.deepEqual(shown.map((t) => t.lines.join(" ")).sort(), ["61.0%", "62.0%", "62.5%", "64.0%", "65.0%", "66.5%", "67.0%", "68.0%"]);
  assert.deepEqual(scene.dropped, []);
  // A label on a column is in the column's text colour, white on the dark revenue column.
  for (const t of shown) if (t.on !== undefined) assert.equal(t.style.color, "#FFFFFF");
  assert.ok(shown.some((t) => t.on !== undefined));
});
