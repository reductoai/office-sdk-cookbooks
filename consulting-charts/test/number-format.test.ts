import assert from "node:assert/strict";
import { test } from "node:test";
import { fmtSignedPct, fmtVal, parseShown, withNumberStyle } from "../src/core/components/shared.ts";
import { numberFormat, numberSymbols } from "../src/core/chart/intl.ts";
import { lineWidth } from "../src/core/chart/text.ts";
import { columnScene } from "../src/core/components/column/scene.ts";
import { texts } from "../src/core/chart/scene.ts";
import { COMBO_QUARTERS } from "./support/cases.ts";

test("a chart's locale gives its numbers the decimal mark and grouping Intl prints for it", () => {
  withNumberStyle({ locale: "de-DE" }, () => {
    assert.equal(fmtVal(1234.5, "€", "m", 1), "€1.234,5m");
    assert.equal(fmtVal(-0.25, "", "", 2), "-0,25");
    assert.equal(fmtVal(950), "950");
    assert.equal(fmtSignedPct(0.123), "+12,3%");
    assert.equal(parseShown("€1.234,5m"), 1234.5);
  });
  withNumberStyle({ locale: "fr-FR" }, () => {
    // Intl groups fr-FR with the narrow no-break space, which the slide fonts cannot draw: a plain one stands in.
    assert.equal(fmtVal(12345.5, "", " €", 1), "12\u00a0345,5 €");
    assert.equal(parseShown("12\u00a0345,5 €"), 12345.5);
    assert.equal(parseShown("12\u202f345,5 €"), 12345.5);
  });
  withNumberStyle({ locale: "de-CH" }, () => assert.equal(parseShown(fmtVal(-1234567.25, "CHF ", "", 2)), -1234567.25));
  withNumberStyle({ locale: "sv-SE" }, () => {
    assert.equal(fmtVal(-1234, "", " kr", 0), "\u22121\u00a0234 kr");
    assert.equal(parseShown("\u22121\u00a0234 kr"), -1234);
  });
  withNumberStyle({ locale: "ar-EG" }, () => assert.equal(parseShown(fmtVal(1234.5, "", "", 1)), 1234.5));
});

test("thousands are grouped by default, in en-US when the chart names no locale, and grouping false turns it off", () => {
  assert.equal(fmtVal(1234.5, "$", "m", 1), "$1,234.5m");
  assert.equal(fmtVal(1234567), "1,234,567");
  assert.equal(fmtSignedPct(12.345, 0), "+1,235%");
  assert.equal(parseShown("$1,234.5m"), 1234.5);
  withNumberStyle({ grouping: false }, () => assert.equal(fmtVal(1234.5, "$", "m", 1), "$1234.5m"));
  withNumberStyle({ locale: "de-DE", grouping: false }, () => assert.equal(fmtVal(1234.5, "", "", 1), "1234,5"));
});

test("the number style ends with its render, even one that throws", () => {
  assert.throws(() =>
    withNumberStyle({ locale: "de-DE" }, () => {
      throw new Error("boom");
    }),
  );
  assert.equal(fmtVal(0.5, "", "", 1), "0.5");
});

test("number formatters are cached per locale, fraction digits and grouping", () => {
  assert.equal(numberFormat("fr-FR", 1), numberFormat("fr-FR", 1));
  assert.notEqual(numberFormat("fr-FR", 1), numberFormat("fr-FR", 2));
  assert.notEqual(numberFormat("fr-FR", 1), numberFormat("fr-FR", 1, false));
  assert.equal(numberSymbols("fr-FR"), numberSymbols("fr-FR"));
});

test("every separator Intl prints for common locales has a measured width", () => {
  const style = { size: 10 };
  const digit = lineWidth("0", style);
  for (const locale of ["en-US", "en-GB", "de-DE", "fr-FR", "de-CH", "fr-CH", "es-ES", "it-IT", "nl-NL", "sv-SE", "nb-NO", "fi-FI", "pl-PL", "cs-CZ", "ru-RU", "pt-BR", "ja-JP", "zh-CN", "en-IN"]) {
    const { group, decimal, minus } = numberSymbols(locale);
    for (const ch of [group, decimal, minus]) {
      const w = lineWidth(ch, style);
      // Separators are narrower than a digit (a minus is a digit's width); none falls back to the digit default.
      assert.ok(w > 0 && w <= digit + 1e-9, `${locale} ${JSON.stringify(ch)} ${w}`);
      if (ch !== "-" && ch !== "\u2212") assert.ok(w < digit, `${locale} ${JSON.stringify(ch)} measures as a digit`);
    }
  }
  assert.equal(lineWidth("1\u202f234", style), lineWidth("1 234", style));
  assert.equal(lineWidth("1\u2019234", style), lineWidth("1'234", style));
});

test("a fr-FR chart draws its grouped labels on one line with a no-break space the fonts have, measured as such", () => {
  const state = { ...COMBO_QUARTERS, locale: "fr-FR", columns: COMBO_QUARTERS.columns.map((c) => ({ ...c, values: [c.values[0]! * 100, c.values[1]!] })) };
  // A render runs the scene in the chart's number style, as insertChart does.
  const shown = texts(withNumberStyle(state, () => columnScene(state)));
  const label = shown.find((t) => t.lines[0] === "$12\u00a0600");
  assert.ok(label, shown.map((t) => t.lines.join(" ")).join(" | "));
  assert.ok(Math.abs(label.box.width - lineWidth("$12\u00a0600", label.style)) < 1e-6);
  assert.ok(!shown.some((t) => /[\u202f\u2009]/.test(t.lines.join(""))), "no space the slide fonts cannot draw");
  assert.ok(shown.some((t) => t.lines[0] === "61,0%"));
});
