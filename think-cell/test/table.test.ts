import assert from "node:assert/strict";
import { test } from "node:test";
import { checkState, harveyFraction } from "../src/core/components/table.ts";

test("harvey ball numbers count quarters, as think-cell's 1 to 4", () => {
  assert.equal(harveyFraction(0), 0);
  assert.equal(harveyFraction(1), 0.25);
  assert.equal(harveyFraction(2), 0.5);
  assert.equal(harveyFraction(3), 0.75);
  assert.equal(harveyFraction(4), 1);
  assert.equal(harveyFraction(0.75), 0.75);
  assert.equal(harveyFraction("◑"), 0.5);
});

test("checkbox codes follow think-cell: 0 empty, 1 tick, 2 cross", () => {
  assert.equal(checkState(0), null);
  assert.equal(checkState(1), true);
  assert.equal(checkState(2), false);
  assert.equal(checkState("2"), false);
  assert.equal(checkState("x"), false);
  assert.equal(checkState("v"), true);
  assert.equal(checkState(true), true);
  assert.equal(checkState("☐"), null);
});
