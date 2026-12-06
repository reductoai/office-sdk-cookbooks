// Dates (and numbers) as the platform's Intl prints them, one cached formatter per locale and options: a chart
// formats thousands of labels. Dates are UTC days, as the date maths is, so no output depends on the machine's zone.

/** The locale of a chart that names none: unambiguous day captions ("Mar 1") and "." decimals. */
export const DEFAULT_LOCALE = "en-US";

const dateFormats = new Map<string, Intl.DateTimeFormat>();

/** The cached UTC date formatter of `locale` (default {@link DEFAULT_LOCALE}) with `opts`. */
export function dateFormat(locale: string | undefined, opts: Intl.DateTimeFormatOptions): Intl.DateTimeFormat {
  const tag = locale || DEFAULT_LOCALE;
  const key = tag + JSON.stringify(opts);
  let f = dateFormats.get(key);
  if (!f) dateFormats.set(key, (f = new Intl.DateTimeFormat(tag, { ...opts, timeZone: "UTC" })));
  return f;
}

/** A day as its number and abbreviated month name in the locale's order ("1 Mar", "Mar 1"), with the year if asked. */
export function fmtDay(ms: number, locale?: string, withYear = false): string {
  return dateFormat(locale, withYear ? { day: "numeric", month: "short", year: "numeric" } : { day: "numeric", month: "short" }).format(ms);
}

const numberFormats = new Map<string, Intl.NumberFormat>();

/**
 * The cached number formatter of `locale` (default {@link DEFAULT_LOCALE}): exactly `decimals` fraction digits, the
 * locale's decimal mark, and its thousands grouping unless `grouping` is false. Plain decimal style only: a chart's
 * units ("$", "m", "%") are free text around the digits.
 */
export function numberFormat(locale: string | undefined, decimals: number, grouping = true): Intl.NumberFormat {
  const tag = locale || DEFAULT_LOCALE;
  const key = tag + "|" + decimals + "|" + grouping;
  let f = numberFormats.get(key);
  if (!f)
    numberFormats.set(key, (f = new Intl.NumberFormat(tag, { minimumFractionDigits: decimals, maximumFractionDigits: decimals, useGrouping: grouping ? "auto" : false })));
  return f;
}

/** The marks a locale prints numbers with, read from Intl's own output so a printed number can be read back. */
export type NumberSymbols = { decimal: string; group: string; minus: string; digits: string[] };

const symbolCache = new Map<string, NumberSymbols>();

/** The decimal mark, group separator, minus sign and digits 0..9 of `locale`, from `formatToParts`. */
export function numberSymbols(locale: string | undefined): NumberSymbols {
  const tag = locale || DEFAULT_LOCALE;
  let s = symbolCache.get(tag);
  if (!s) {
    const f = new Intl.NumberFormat(tag, { minimumFractionDigits: 1, useGrouping: true });
    const part = (type: string) => f.formatToParts(-1234567.5).find((p) => p.type === type)?.value ?? "";
    const plain = numberFormat(tag, 0, false);
    s = { decimal: part("decimal"), group: part("group"), minus: part("minusSign") || "-", digits: [...Array(10).keys()].map((d) => plain.format(d)) };
    symbolCache.set(tag, s);
  }
  return s;
}

/** Whether `tag` is a well-formed BCP 47 language tag. */
export function isLocale(tag: string): boolean {
  try {
    return Intl.getCanonicalLocales(tag).length === 1;
  } catch {
    return false;
  }
}
