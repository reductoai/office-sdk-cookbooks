import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_LOGO_WALL, type LogoWallState, logoWallLayout, logoWallScene } from "../src/core/components/logo-wall.ts";
import { flatten, texts, type Mark } from "../src/core/chart/scene.ts";
import { COLORS, SPACE, STROKE } from "../src/core/chart/theme.ts";

const boxes = (s: LogoWallState) => flatten(logoWallScene(s).marks).filter((m): m is Extract<Mark, { kind: "rect" }> => m.kind === "rect" && m.role === "logo");
const all = (s: LogoWallState) => s.groups.flatMap((g) => g.logos);

test("every logo is one box named after it, all of one size, every name of one size", () => {
  for (const layout of ["columns", "rows"] as const) {
    const s = { ...DEFAULT_LOGO_WALL, layout };
    const bs = boxes(s);
    assert.deepEqual(bs.map((b) => b.name), all(s));
    for (const b of bs) {
      assert.ok(Math.abs(b.rect.width - bs[0]!.rect.width) < 1e-6 && Math.abs(b.rect.height - bs[0]!.rect.height) < 1e-6);
      const aspect = b.rect.width / b.rect.height;
      assert.ok(aspect >= SPACE.logo / 2 - 1e-6 && aspect <= SPACE.logo * 2 + 1e-6, "within double the logo aspect either way");
    }
    const names = texts(logoWallScene(s)).filter((t) => t.role === "logo-name");
    assert.equal(names.length, bs.length);
    assert.equal(new Set(names.map((t) => t.style.size)).size, 1);
  }
});

test("without perRow, each group takes the count that gives the largest placeholder", () => {
  const one = { ...DEFAULT_LOGO_WALL, groups: [{ label: "", logos: all(DEFAULT_LOGO_WALL) }] };
  for (const layout of ["columns", "rows"] as const)
    for (const [w, h] of [[864, 380], [420, 300], [300, 500]]) {
      const s = { ...one, layout, widthPt: w, heightPt: h };
      const auto = logoWallLayout(s, 10).base;
      for (let k = 1; k <= 23; k++) assert.ok(auto >= logoWallLayout({ ...s, perRow: k }, 10).base - 1e-6, `${layout} ${w}x${h} perRow ${k}`);
    }
});

test("in columns a group's width follows its logos per row, and boxes line up across groups", () => {
  const g = logoWallLayout(DEFAULT_LOGO_WALL, 10);
  g.ks.forEach((k, i) => assert.ok(Math.abs(g.ws[i]! - Math.max(k * g.w + (k - 1) * g.gap, 0)) < 1e-6 || g.ws[i]! > k * g.w));
  const tops = new Set(boxes(DEFAULT_LOGO_WALL).map((b) => b.rect.top.toFixed(3)));
  assert.ok(tops.size <= Math.max(...DEFAULT_LOGO_WALL.groups.map((gr, i) => Math.ceil(gr.logos.length / g.ks[i]!))));
});

test("perRow sets the count for every group, in both layouts", () => {
  for (const layout of ["columns", "rows"] as const) {
    const s = { ...DEFAULT_LOGO_WALL, layout, perRow: 3 };
    const g = logoWallLayout(s, 10);
    assert.deepEqual(g.ks, s.groups.map((gr) => Math.min(3, gr.logos.length)));
    const bs = boxes(s);
    const first = s.groups[3]!.logos.map((n) => bs.find((b) => b.name === n)!.rect);
    assert.ok(Math.abs(first[3]!.left - first[0]!.left) < 1e-6, "the fourth logo starts a new row");
    assert.ok(first[3]!.top > first[0]!.top);
  }
});

test("a highlighted logo has an accent border in the heavy weight and a bold name", () => {
  const s = DEFAULT_LOGO_WALL;
  const sc = logoWallScene(s);
  for (const b of boxes(s)) {
    const on = s.highlight.includes(b.name!);
    assert.equal(b.stroke?.color, on ? s.accentColor : COLORS.hairline);
    assert.equal(b.stroke?.weight, on ? STROKE.heavy : STROKE.grid);
    assert.equal(b.fill, COLORS.paper);
    const t = texts(sc).find((x) => x.key === b.key && x.role === "logo-name")!;
    assert.equal(!!t.style.bold, on);
  }
});

test("a name too long for the smallest size drops with a reason", () => {
  const long = "Supercalifragilisticexpialidociousness-Incorporated-Holdings-International";
  const s = { ...DEFAULT_LOGO_WALL, widthPt: 200, heightPt: 120, groups: [{ label: "", logos: [long, "Brightkeel", "Lumora"] }] };
  const sc = logoWallScene(s);
  assert.equal(boxes(s).length, 3);
  assert.deepEqual(sc.dropped.map((d) => d.text), [long]);
  assert.match(sc.dropped[0]!.reason, /logo box/);
});
