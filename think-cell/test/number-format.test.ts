import assert from "node:assert/strict";
import { test } from "node:test";
import {
  fmtSignedPct,
  fmtVal,
  parseShown,
  withNumberFormat,
} from "../src/core/components/shared.ts";

test("a decimal comma and thousands point follow the chart's number format, as a German locale", () => {
  withNumberFormat({ decimal: ",", group: "." }, () => {
    assert.equal(fmtVal(1234.5, "€", "m", 1), "€1.234,5m");
    assert.equal(fmtVal(-0.25, "", "", 2), "-0,25");
    assert.equal(fmtVal(950), "950");
    assert.equal(fmtSignedPct(0.123), "+12,3%");
    assert.equal(parseShown("€1.234,5m"), 1234.5);
  });
  assert.equal(fmtVal(1234.5, "", "", 1), "1234.5");
});

test("the number format ends with its render, even one that throws", () => {
  assert.throws(() =>
    withNumberFormat({ decimal: "," }, () => {
      throw new Error("boom");
    }),
  );
  assert.equal(fmtVal(0.5, "", "", 1), "0.5");
});
