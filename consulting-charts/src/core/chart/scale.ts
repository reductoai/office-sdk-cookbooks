// Scales: a domain (ends, ticks, the axis transform) mapped onto a range in points.
import { dateFormat } from "./intl.ts";
import { OFFICE, SPACE, TICK_INTERVALS } from "./theme.ts";

/** An axis's values: ends, ticks and the transform to axis coordinates (log10, or squashed across a break). */
export type Domain = {
  min: number;
  max: number;
  ticks: number[];
  /** Decimals that show every tick distinctly. */
  decimals: number;
  /** The axis coordinate of a value; linear in position. Native charts are given these. */
  t: (v: number) => number;
  log?: boolean;
  /** A break: values from `from` to `to` share a gap of `gap` axis units. */
  cut?: { from: number; to: number; gap: number };
};

export type Scale = Domain & {
  /** Position of `min` and of `max`; `r1 < r0` for an upward value axis. */
  r0: number;
  r1: number;
  map: (v: number) => number;
  /** Position of an axis coordinate. */
  mapT: (t: number) => number;
  invertT: (pos: number) => number;
};

/** Relative slack for comparing computed values. */
export const EPS = 1e-9;
const id = (v: number) => v;

/** The nice step (1, 2, 2.5 or 5 times a power of ten) at least `raw`. */
export function niceStep(raw: number): number {
  if (!(raw > 0)) return 1;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const n = raw / mag;
  return (n <= 1 + EPS ? 1 : n <= 2 + EPS ? 2 : n <= 2.5 + EPS ? 2.5 : n <= 5 + EPS ? 5 : 10) * mag;
}

/** The largest 1, 2 or 5 times a power of ten at most `v` (strictly below it when `below`). */
export function niceFloor(v: number, below = false): number {
  const x = below ? v * (1 - EPS) : v * (1 + EPS);
  if (!(x > 0)) return 1;
  const mag = 10 ** Math.floor(Math.log10(x));
  return [5, 2, 1].map((m) => m * mag).find((m) => m <= x) ?? mag;
}

/** Decimals that show a step: 2.5 needs one, 0.25 two. */
export function stepDecimals(step: number): number {
  for (let d = 0; d < 10; d++) if (Math.abs(Math.round(step * 10 ** d) - step * 10 ** d) < 1e-6) return d;
  return 10;
}

/** How many intervals fit on an axis `len` long when each tick label takes `extent` plus `space` along it. */
const maxIntervals = (len: number, extent: number, space: number) =>
  Math.max(1, Math.floor(len / Math.max(EPS, extent + space)));

const stepsOf = (min: number, max: number, step: number) => {
  const out: number[] = [];
  for (let i = 0, v = min; v <= max + step * 1e-6; v = min + ++i * step) out.push(Math.abs(v) < step * 1e-9 ? 0 : v);
  return out;
};

/**
 * A linear axis: nice ticks, at most `intervals` of them, from the first tick at or below `lo` to the first at or
 * above `hi`. With `zero`, positive data starts at zero unless its spread is small (Excel's rule). Fixed ends
 * replace the automatic ones; a fixed `step` replaces the nice one.
 */
/**
 * The domain `make(k)` with the most tick intervals, up to `TICK_INTERVALS`, whose labels, `extent` long along the
 * axis, keep `space` between them on an axis `len` long. The label room is a floor on the spacing, not its target.
 */
export function fitTicks(make: (intervals: number) => Domain, len: number, extent: (d: Domain) => number, space: number): Domain {
  const most = (e: number) => Math.min(TICK_INTERVALS, maxIntervals(len, e, space));
  let d = make(most(0));
  for (let k = most(extent(d)); k >= 1; k--) {
    d = make(k);
    if (len / Math.max(1, d.ticks.length - 1) >= extent(d) + space) break;
  }
  return d;
}

export function linear(
  lo: number,
  hi: number,
  intervals: number,
  opts: { zero?: boolean; min?: number; max?: number; step?: number } = {},
): Domain {
  if (!(hi > lo)) [lo, hi] = [lo, lo + (Math.abs(lo) || 1)];
  if (opts.zero && lo >= 0 && hi - lo > hi * OFFICE.zeroShare) lo = 0;
  if (opts.min !== undefined || opts.max !== undefined) {
    const auto = linear(lo, hi, intervals, { step: opts.step });
    const min = opts.min ?? auto.min;
    const max = Math.max(opts.max ?? auto.max, min + EPS);
    const step = opts.step && opts.step > 0 ? opts.step : niceStep((max - min) / intervals);
    const ticks = stepsOf(Math.ceil(min / step - 1e-6) * step, max, step);
    return { min, max, ticks, decimals: stepDecimals(step), t: id };
  }
  const step = opts.step && opts.step > 0 ? opts.step : niceStep((hi - lo) / intervals);
  const min = Math.floor(lo / step + 1e-6) * step;
  const max = Math.max(Math.ceil(hi / step - 1e-6) * step, min + step);
  return { min, max, ticks: stepsOf(min, max, step), decimals: stepDecimals(step), t: id };
}

/** A log axis from the decade at or below `lo` to the one at or above `hi`; a single decade also ticks 2 and 5. */
export function log(lo: number, hi: number, opts: { min?: number; max?: number } = {}): Domain {
  if (!(lo > 0)) lo = hi > 0 ? hi : 1;
  if (!(hi >= lo)) hi = lo;
  const e0 = Math.floor(Math.log10(lo) + EPS);
  const e1 = Math.max(e0 + 1, Math.ceil(Math.log10(hi) - EPS));
  const min = opts.min !== undefined && opts.min > 0 ? opts.min : 10 ** e0;
  const max = Math.max(opts.max ?? 10 ** e1, min * 10);
  const ticks: number[] = [];
  const mult = max / min <= 10 + EPS ? [1, 2, 5] : [1];
  for (let d = 10 ** Math.floor(Math.log10(min) + EPS); d <= max * (1 + EPS); d *= 10)
    for (const m of mult) if (d * m >= min * (1 - EPS) && d * m <= max * (1 + EPS)) ticks.push(d * m);
  return { min, max, ticks, decimals: Math.max(0, -Math.floor(Math.log10(min) + EPS)), t: Math.log10, log: true };
}

/**
 * A linear axis cut by a break: nice ticks below `from`, then `to` and the data's top above it. The cut takes
 * `gapPt` of an axis `len` long.
 */
export function broken(
  lo: number,
  hi: number,
  cut: { from: number; to: number },
  intervals: number,
  len: number,
  gapPt: number,
): Domain {
  const lower = linear(Math.min(lo, cut.from), cut.from, intervals, { zero: true });
  const max = Math.max(cut.to, hi);
  const kept = cut.from - lower.min + (max - cut.to);
  const gap = (gapPt * kept) / Math.max(EPS, len - gapPt);
  const t = (v: number) =>
    v <= cut.from ? v : v >= cut.to ? v - (cut.to - cut.from) + gap : cut.from + ((v - cut.from) / (cut.to - cut.from)) * gap;
  const step = lower.ticks[1]! - lower.ticks[0]!;
  const ticks = [...lower.ticks.filter((v) => v < cut.from - step * 1e-6), ...stepsOf(cut.to, max, step)];
  return { ...lower, max, ticks, t, cut: { ...cut, gap } };
}

/** Maps a domain onto positions `r0` (at min) to `r1` (at max). */
export function scale(d: Domain, r0: number, r1: number): Scale {
  const t0 = d.t(d.min);
  const t1 = d.t(d.max);
  const k = (r1 - r0) / (t1 - t0 || 1);
  const mapT = (t: number) => r0 + (t - t0) * k;
  return { ...d, r0, r1, mapT, map: (v) => mapT(d.t(v)), invertT: (p) => t0 + (p - r0) / k };
}

/** Categories in bands: `inner` is the gap between bands and `outer` the margin at each end, as shares of a step. */
export function band(n: number, r0: number, r1: number, inner: number = SPACE.bandGap, outer = inner / 2) {
  const step = (r1 - r0) / Math.max(EPS, n - inner + 2 * outer);
  const width = step * (1 - inner);
  const start = (i: number) => r0 + step * (outer + i);
  const centre = (i: number) => start(i) + width / 2;
  /** A category's whole step, its band and half the gaps beside it: room for its label. */
  const slot = (i: number): [number, number] => [centre(i) - step / 2, centre(i) + step / 2];
  return { step, width, start, centre, slot };
}

/** Each point's slot along an axis: halfway to its neighbours (sorted points), as far the other way at the ends. */
export function slotsOf(xs: number[], alone: [number, number]): [number, number][] {
  if (xs.length < 2) return xs.map(() => alone);
  return xs.map((x, i) => {
    const a = i > 0 ? (x - xs[i - 1]!) / 2 : undefined;
    const b = i < xs.length - 1 ? (xs[i + 1]! - x) / 2 : undefined;
    return [x - (a ?? b!), x + (b ?? a!)];
  });
}

/** One day in milliseconds; dates on a time scale are UTC midnights. */
export const DAY_MS = 86_400_000;

/** A `YYYY-MM-DD` day (or any date Date.parse reads) as its UTC midnight; NaN when absent or unreadable. */
export function parseDay(iso: string | undefined): number {
  const m = iso && /^(\d{4})-(\d{2})-(\d{2})/.exec(iso.trim());
  return m ? Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : iso ? Date.parse(iso) : NaN;
}
export const dayIso = (ms: number) => new Date(ms).toISOString().slice(0, 10);

export type TimeUnit = "year" | "quarter" | "month" | "week" | "day";
/** Coarsest first. */
const TIME_UNITS: TimeUnit[] = ["year", "quarter", "month", "week", "day"];
/** A calendar cell from `start` to `end` (exclusive) with its names, longest first; draw the first that fits. */
export type TimeCell = { start: number; end: number; names: string[] };
export type WeekStart = "sunday" | "monday";

const ymd = (ms: number) => {
  const d = new Date(ms);
  return [d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCDay()] as const;
};
const pad2 = (n: number) => String(n).padStart(2, "0");

/** ISO 8601 week number of a day. */
export function isoWeek(ms: number): number {
  const [y, m, d, wd] = ymd(ms);
  const thu = Date.UTC(y, m, d + 3 - ((wd + 6) % 7));
  return 1 + Math.floor((thu - Date.UTC(ymd(thu)[0], 0, 1)) / (7 * DAY_MS));
}

/** US week number: weeks start on Sunday and week 1 holds January 1st. */
export function usWeek(ms: number): number {
  const jan1 = Date.UTC(ymd(ms)[0], 0, 1);
  return 1 + Math.floor((ms - (jan1 - ymd(jan1)[3] * DAY_MS)) / (7 * DAY_MS));
}

/** The start of the unit holding `ms` and the start of the next one. */
function unitAt(unit: TimeUnit, ms: number, weekStart: WeekStart): [number, number] {
  const [y, m, d, wd] = ymd(ms);
  if (unit === "year") return [Date.UTC(y, 0, 1), Date.UTC(y + 1, 0, 1)];
  if (unit === "quarter") return [Date.UTC(y, m - (m % 3), 1), Date.UTC(y, m - (m % 3) + 3, 1)];
  if (unit === "month") return [Date.UTC(y, m, 1), Date.UTC(y, m + 1, 1)];
  if (unit === "day") return [Date.UTC(y, m, d), Date.UTC(y, m, d + 1)];
  const s = Date.UTC(y, m, d - (weekStart === "sunday" ? wd : (wd + 6) % 7));
  // A US week is cut at New Year so that each part carries its own year's number.
  const ny = Date.UTC(y + 1, 0, 1);
  const cutAt = weekStart === "sunday" && ny < s + 7 * DAY_MS ? ny : s + 7 * DAY_MS;
  const ly = Date.UTC(y, 0, 1);
  return weekStart === "sunday" && s < ly ? [ly, cutAt] : [s, cutAt];
}

function names(unit: TimeUnit, start: number, withYear: boolean, weekStart: WeekStart, locale?: string): string[] {
  const [y, m, d] = ymd(start);
  const year = withYear ? [" " + y] : [];
  if (unit === "year") return [String(y), "'" + pad2(y % 100)];
  if (unit === "quarter") return [...year.map((s) => `Q${Math.floor(m / 3) + 1}${s}`), `Q${Math.floor(m / 3) + 1}`];
  if (unit === "month") {
    const long = withYear ? [dateFormat(locale, { month: "short", year: "numeric" }).format(start)] : [];
    return [...long, dateFormat(locale, { month: "short" }).format(start)];
  }
  if (unit === "week") return [pad2(weekStart === "sunday" ? usWeek(start) : isoWeek(start))];
  return [String(d)];
}

/**
 * The cells of one calendar unit covering [lo, hi), cut to it. With `withYear`, names carry the year first. Month
 * names are the `locale`'s (default en-US).
 */
export function calendar(
  unit: TimeUnit,
  lo: number,
  hi: number,
  opts: { withYear?: boolean; weekStart?: WeekStart; locale?: string } = {},
): TimeCell[] {
  const ws = opts.weekStart ?? "sunday";
  const out: TimeCell[] = [];
  for (let at = lo; at < hi; ) {
    const [s, e] = unitAt(unit, at, ws);
    out.push({ start: Math.max(s, lo), end: Math.min(e, hi), names: names(unit, s, !!opts.withYear, ws, opts.locale) });
    at = e;
  }
  return out;
}

const DURATION: Record<TimeUnit, number> = { year: 365, quarter: 91, month: 30, week: 7, day: 1 };

/**
 * A time axis over [lo, hi) drawn `len` long: calendar tiers, coarse to fine. Without `units`, the finest unit is
 * the finest whose shortest name, `width(name)` plus `space`, fits a whole cell; above it is the next coarser unit
 * (months above days). The top tier carries the year when no tier is years. Ticks are the finest tier's cell starts.
 */
export function timeAxis(
  lo: number,
  hi: number,
  len: number,
  width: (name: string) => number,
  space: number,
  opts: { units?: TimeUnit[]; weekStart?: WeekStart; locale?: string } = {},
): { domain: Domain; tiers: { unit: TimeUnit; cells: TimeCell[] }[] } {
  const perDay = len / Math.max(EPS, (hi - lo) / DAY_MS);
  const fits = (u: TimeUnit) =>
    calendar(u, lo, hi, opts).every((c) => width(c.names.at(-1)!) + space <= DURATION[u] * perDay);
  const finest = [...TIME_UNITS].reverse().find((u, i, all) => fits(u) || i === all.length - 1)!;
  const units = opts.units?.length
    ? TIME_UNITS.filter((u) => opts.units!.includes(u))
    : finest === "year"
      ? ["year" as const]
      : [finest === "day" ? ("month" as const) : TIME_UNITS[TIME_UNITS.indexOf(finest) - 1]!, finest];
  const withYear = !units.includes("year");
  const tiers = units.map((unit, i) => ({ unit, cells: calendar(unit, lo, hi, { ...opts, withYear: withYear && !i }) }));
  const ticks = tiers.at(-1)!.cells.map((c) => c.start);
  return { domain: { min: lo, max: hi, ticks, decimals: 0, t: id }, tiers };
}

