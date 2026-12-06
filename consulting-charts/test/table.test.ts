import assert from "node:assert/strict";
import { test } from "node:test";
import { DEFAULT_TABLE, type TableState, checkState, harveyFraction, tableScene } from "../src/core/components/table.ts";
import { flatten, texts } from "../src/core/chart/scene.ts";
import { lineHeight } from "../src/core/chart/text.ts";

test("harvey ball numbers count quarters, 1 to 4", () => {
  assert.equal(harveyFraction(0), 0);
  assert.equal(harveyFraction(1), 0.25);
  assert.equal(harveyFraction(2), 0.5);
  assert.equal(harveyFraction(3), 0.75);
  assert.equal(harveyFraction(4), 1);
  assert.equal(harveyFraction(0.75), 0.75);
  assert.equal(harveyFraction("◑"), 0.5);
});

test("checkbox codes: 0 empty, 1 tick, 2 cross", () => {
  assert.equal(checkState(0), null);
  assert.equal(checkState(1), true);
  assert.equal(checkState(2), false);
  assert.equal(checkState("2"), false);
  assert.equal(checkState("x"), false);
  assert.equal(checkState("v"), true);
  assert.equal(checkState(true), true);
  assert.equal(checkState("☐"), null);
});

const sizes = (state: TableState) => new Set(texts(tableScene(state)).map((t) => t.style.size));

test("a table set to fit takes the largest text at which its rows stay double-spaced", () => {
  const [fit] = sizes({ ...DEFAULT_TABLE, fontSize: "fit" });
  const rows = DEFAULT_TABLE.rows.length;
  assert.ok(fit! > 14, `fit is ${fit}`);
  // Double-spaced rows and at least a one-line header fit the frame; one size up they would not.
  assert.ok((2 * rows + 1) * lineHeight(fit!) <= DEFAULT_TABLE.heightPt);
  assert.ok((2 * rows + 2) * lineHeight(fit! + 1) > DEFAULT_TABLE.heightPt);
  // A short frame brings it under the default, like any size that does not fit.
  const [small] = sizes({ ...DEFAULT_TABLE, heightPt: 150, fontSize: "fit" });
  assert.ok(small! < 14, `fit in a short frame is ${small}`);
});

test("symbols grow with the table's text", () => {
  const ball = (state: TableState) =>
    flatten(tableScene(state).marks).flatMap((m) => (m.kind === "disc" ? [m.disc.r] : []))[0]!;
  assert.ok(ball({ ...DEFAULT_TABLE, fontSize: 20 }) > ball(DEFAULT_TABLE));
});
