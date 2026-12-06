import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_LOGO_WALL, type LogoWallState } from "../src/core/components/logo-wall.ts";
import { detectRange, freshWorkbook, workbookToState } from "../src/sheet/datasheet.ts";

const K = "reducto.logo-wall" as const;

test("the logo wall comes back from its datasheet unchanged: a column per group, its label as the header", () => {
  const wb = freshWorkbook(K, DEFAULT_LOGO_WALL);
  const sheet = wb.sheet(0);
  assert.equal(sheet.value(0, 1), DEFAULT_LOGO_WALL.groups[1]!.label);
  assert.equal(sheet.value(2, 1), DEFAULT_LOGO_WALL.groups[1]!.logos[1]);
  const res = workbookToState(K, wb, detectRange(wb), DEFAULT_LOGO_WALL);
  assert.deepEqual(res.problems, []);
  assert.deepEqual((res.state as LogoWallState).groups, DEFAULT_LOGO_WALL.groups);
  assert.deepEqual((res.state as LogoWallState).highlight, DEFAULT_LOGO_WALL.highlight);
});

test("a plain wall (one group, no label) comes back as one group", () => {
  const s = { ...DEFAULT_LOGO_WALL, highlight: [], groups: [{ label: "", logos: ["Lumora", "Brightkeel", "Sablewood"] }] };
  const wb = freshWorkbook(K, s);
  const res = workbookToState(K, wb, detectRange(wb), s);
  assert.deepEqual(res.problems, []);
  assert.deepEqual((res.state as LogoWallState).groups, s.groups);
});

test("a name twice on the datasheet is flagged", () => {
  const s = { ...DEFAULT_LOGO_WALL, groups: [{ label: "A", logos: ["Lumora", "Brightkeel"] }, { label: "B", logos: ["Lumora"] }] };
  const wb = freshWorkbook(K, s);
  const res = workbookToState(K, wb, detectRange(wb), s);
  assert.match(res.problems[0]?.text ?? "", /already on the wall/);
});
