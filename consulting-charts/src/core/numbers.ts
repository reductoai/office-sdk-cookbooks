/** Excel helpers as pure functions: rounding that keeps totals and the CAGR. */

/** Rounds to `decimals` so the parts still sum to `total` (default: their rounded sum), moving the fewest units. */
export function roundFlexibly(values: number[], decimals = 0, total?: number): number[] {
  const k = 10 ** decimals;
  const scaled = values.map((v) => v * k);
  const floors = scaled.map(Math.floor);
  const want = Math.round((total ?? values.reduce((a, b) => a + b, 0)) * k);
  let short = want - floors.reduce((a, b) => a + b, 0);
  const order = scaled
    .map((v, i) => ({ i, frac: v - floors[i]! }))
    .sort((a, b) => (short >= 0 ? b.frac - a.frac : a.frac - b.frac));
  const out = [...floors];
  for (let j = 0; short !== 0 && order.length > 0; j = (j + 1) % order.length) {
    out[order[j]!.i]! += Math.sign(short);
    short -= Math.sign(short);
  }
  return out.map((v) => +(v / k).toFixed(decimals));
}

/** Compound annual growth from `start` to `end` over `periods` years. */
export function cagr(start: number, end: number, periods: number): number {
  return (end / start) ** (1 / periods) - 1;
}

/** Forced rounding: up, down or to the nearest multiple of `multiple` (0.1, 0.5, 5…). */
export function roundTo(
  value: number,
  multiple: number,
  mode: "up" | "down" | "nearest" = "nearest",
): number {
  const q = value / multiple;
  const n =
    mode === "up" ? Math.ceil(q - 1e-9) : mode === "down" ? Math.floor(q + 1e-9) : Math.round(q);
  const digits = Math.max(0, -Math.floor(Math.log10(multiple)) + 1);
  return +(n * multiple).toFixed(digits);
}
