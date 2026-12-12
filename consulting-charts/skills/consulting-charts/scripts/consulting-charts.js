// consulting-charts, built from src/core 73a119c5d1151321. Do not edit.
import { componentId, groupFallback, insertComponent, listComponents, updateComponent } from "@reductoai/pptx/components";
import { PowerPointPresentation } from "@reductoai/pptx/officejs";
// src/core/chart/geom.ts
var radians = (deg) => deg * Math.PI / 180;
var right = (r) => r.left + r.width;
/** Radians to degrees, for rotated marks. */
var degrees = (rad) => rad * 180 / Math.PI;
var bottom = (r) => r.top + r.height;
var centre = (r) => ({
	x: r.left + r.width / 2,
	y: r.top + r.height / 2
});
var rectAt = (left, top, width, height) => ({
	left,
	top,
	width,
	height
});
var inset = (r, d) => rectAt(r.left + d, r.top + d, Math.max(0, r.width - 2 * d), Math.max(0, r.height - 2 * d));
/** Whether two boxes share area more than `slack` deep on both axes. */
var rectsMeet = (a, b, slack = 0) => Math.min(right(a), right(b)) - Math.max(a.left, b.left) > slack && Math.min(bottom(a), bottom(b)) - Math.max(a.top, b.top) > slack;
var contains = (outer, r, slack = 1e-6) => r.left >= outer.left - slack && r.top >= outer.top - slack && right(r) <= right(outer) + slack && bottom(r) <= bottom(outer) + slack;
/** The point of a box nearest to `p`. */
var nearestIn = (r, p) => ({
	x: Math.max(r.left, Math.min(p.x, right(r))),
	y: Math.max(r.top, Math.min(p.y, bottom(r)))
});
var discMeetsRect = (d, r, slack = 0) => {
	const q = nearestIn(r, d);
	return Math.hypot(q.x - d.x, q.y - d.y) < d.r - slack;
};
/** Whether a box lies inside a disc. */
var rectInDisc = (r, d) => [r.left, right(r)].every((x) => [r.top, bottom(r)].every((y) => Math.hypot(x - d.x, y - d.y) <= d.r));
/** Liang-Barsky clip of a segment to a box; null when it misses. */
function clipSegment([a, b], r) {
	if (![
		a.x,
		a.y,
		b.x,
		b.y
	].every(Number.isFinite)) return null;
	const dx = b.x - a.x;
	const dy = b.y - a.y;
	let t0 = 0;
	let t1 = 1;
	for (const [p, q] of [
		[-dx, a.x - r.left],
		[dx, right(r) - a.x],
		[-dy, a.y - r.top],
		[dy, bottom(r) - a.y]
	]) {
		if (p === 0) {
			if (q < 0) return null;
			continue;
		}
		const t = q / p;
		if (p < 0) t0 = Math.max(t0, t);
		else t1 = Math.min(t1, t);
	}
	if (t1 - t0 < 1e-9) return null;
	const at = (t) => ({
		x: a.x + dx * t,
		y: a.y + dy * t
	});
	return [at(t0), at(t1)];
}
var segmentMeetsRect = (s, r) => clipSegment(s, r) !== null;
/** The pieces of a segment outside every rect, in order: a line broken where it would cross text. */
function cutSegment(seg, rects) {
	const [a, b] = seg;
	const len2 = (b.x - a.x) ** 2 + (b.y - a.y) ** 2 || 1;
	const t = (p) => ((p.x - a.x) * (b.x - a.x) + (p.y - a.y) * (b.y - a.y)) / len2;
	const at = (k) => ({
		x: a.x + (b.x - a.x) * k,
		y: a.y + (b.y - a.y) * k
	});
	const holes = rects.flatMap((r) => clipSegment(seg, r) ?? []).reduce((out, p, i, all) => i % 2 ? [...out, [t(all[i - 1]), t(p)].sort((x, y) => x - y)] : out, []).sort((x, y) => x[0] - y[0]);
	const out = [];
	let from = 0;
	for (const [h0, h1] of holes) {
		if (h0 > from + 1e-9) out.push([at(from), at(h0)]);
		from = Math.max(from, h1);
	}
	if (from < 1 - 1e-9) out.push([at(from), b]);
	return out;
}
var cross = (o, a, b) => (a.x - o.x) * (b.y - o.y) - (a.y - o.y) * (b.x - o.x);
/** Whether two segments cross (touching ends do not count). */
var segmentsCross = ([a, b], [c, d]) => cross(a, b, c) * cross(a, b, d) < 0 && cross(c, d, a) * cross(c, d, b) < 0;
/** Whether a segment passes through a disc's interior. */
function segmentMeetsDisc([a, b], d, slack = 0) {
	const dx = b.x - a.x;
	const dy = b.y - a.y;
	const len2 = dx * dx + dy * dy;
	const t = len2 ? Math.max(0, Math.min(1, ((d.x - a.x) * dx + (d.y - a.y) * dy) / len2)) : 0;
	return Math.hypot(a.x + dx * t - d.x, a.y + dy * t - d.y) < d.r - slack;
}
/** A geometric obstacle: what label placement and the scene checks test against. */
/** `n` + 1 points along the cubic Bézier from `a` to `d` with control points `b` and `c`. */
function cubic(a, b, c, d, n) {
	return Array.from({ length: n + 1 }, (_, i) => {
		const t = i / n;
		const u = 1 - t;
		const [ka, kb, kc, kd] = [
			u * u * u,
			3 * u * u * t,
			3 * u * t * t,
			t * t * t
		];
		return {
			x: ka * a.x + kb * b.x + kc * c.x + kd * d.x,
			y: ka * a.y + kb * b.y + kc * c.y + kd * d.y
		};
	});
}
var edgesOf = (pts) => pts.map((p, i) => [p, pts[(i + 1) % pts.length]]);
/** Even-odd point in polygon. */
function insidePolygon(p, pts) {
	let inside = false;
	for (const [a, b] of edgesOf(pts)) if (a.y > p.y !== b.y > p.y && p.x < a.x + (p.y - a.y) * (b.x - a.x) / (b.y - a.y)) inside = !inside;
	return inside;
}
var polygonMeetsRect = (pts, r) => edgesOf(pts).some((e) => segmentMeetsRect(e, r)) || insidePolygon(centre(r), pts);
var shapeMeetsRect = (s, r, slack = 0) => s.kind === "rect" ? rectsMeet(s.rect, r, slack) : s.kind === "disc" ? discMeetsRect(s.disc, r, slack) : s.kind === "polygon" ? polygonMeetsRect(s.points, inset(r, slack)) : segmentMeetsRect(s.seg, inset(r, slack));
var shapeMeetsSegment = (s, seg) => s.kind === "rect" ? segmentMeetsRect(seg, s.rect) : s.kind === "disc" ? segmentMeetsDisc(seg, s.disc) : s.kind === "polygon" ? edgesOf(s.points).some((e) => segmentsCross(seg, e)) || insidePolygon(seg[0], s.points) : segmentsCross(seg, s.seg);
var dateFormats = /* @__PURE__ */ new Map();
/** The cached UTC date formatter of `locale` (default {@link DEFAULT_LOCALE}) with `opts`. */
function dateFormat(locale, opts) {
	const tag = locale || "en-US";
	const key = tag + JSON.stringify(opts);
	let f = dateFormats.get(key);
	if (!f) dateFormats.set(key, f = new Intl.DateTimeFormat(tag, {
		...opts,
		timeZone: "UTC"
	}));
	return f;
}
/** A day as its number and abbreviated month name in the locale's order ("1 Mar", "Mar 1"), with the year if asked. */
function fmtDay(ms, locale, withYear = false) {
	return dateFormat(locale, withYear ? {
		day: "numeric",
		month: "short",
		year: "numeric"
	} : {
		day: "numeric",
		month: "short"
	}).format(ms);
}
var numberFormats = /* @__PURE__ */ new Map();
/**
* The cached number formatter of `locale` (default {@link DEFAULT_LOCALE}): exactly `decimals` fraction digits, the
* locale's decimal mark, and its thousands grouping unless `grouping` is false. Plain decimal style only: a chart's
* units ("$", "m", "%") are free text around the digits.
*/
function numberFormat(locale, decimals, grouping = true) {
	const tag = locale || "en-US";
	const key = tag + "|" + decimals + "|" + grouping;
	let f = numberFormats.get(key);
	if (!f) numberFormats.set(key, f = new Intl.NumberFormat(tag, {
		minimumFractionDigits: decimals,
		maximumFractionDigits: decimals,
		useGrouping: grouping ? "auto" : false
	}));
	return f;
}
var symbolCache = /* @__PURE__ */ new Map();
/** The decimal mark, group separator, minus sign and digits 0..9 of `locale`, from `formatToParts`. */
function numberSymbols(locale) {
	const tag = locale || "en-US";
	let s = symbolCache.get(tag);
	if (!s) {
		const f = new Intl.NumberFormat(tag, {
			minimumFractionDigits: 1,
			useGrouping: true
		});
		const part = (type) => f.formatToParts(-1234567.5).find((p) => p.type === type)?.value ?? "";
		const plain = numberFormat(tag, 0, false);
		s = {
			decimal: part("decimal"),
			group: part("group"),
			minus: part("minusSign") || "-",
			digits: [...Array(10).keys()].map((d) => plain.format(d))
		};
		symbolCache.set(tag, s);
	}
	return s;
}
/** Whether `tag` is a well-formed BCP 47 language tag. */
function isLocale(tag) {
	try {
		return Intl.getCanonicalLocales(tag).length === 1;
	} catch {
		return false;
	}
}
// src/core/chart/theme.ts
/** Line pitch of one text line, in em; also what the engine draws. */
var LINE_HEIGHT = 1.2;
var COLORS = {
	ink: "#000000",
	/** Quadrant names and other secondary text. */
	muted: "#7F7F7F",
	onDark: "#FFFFFF",
	fallback: "#BFBFBF",
	/** Pale rules that text may cross: a time grid. */
	grid: "#D9D9D9",
	/** A shaded range behind marks. */
	shade: "#EDEDED",
	paper: "#FFFFFF",
	/** Rules between table rows and process-flow rows. */
	hairline: "#BFBFBF"
};
/**
* A rating's block arrow, from negative to positive: its colour, and the degrees it turns clockwise from pointing
* right (down, down-right, right, up-right, up).
*/
var RATING = {
	negative: {
		color: "#C00000",
		angle: 90
	},
	"medium-low": {
		color: "#EB8A8A",
		angle: 45
	},
	neutral: {
		color: "#F2B134",
		angle: 0
	},
	"medium-high": {
		color: "#8CC46E",
		angle: 315
	},
	positive: {
		color: "#3A9A3A",
		angle: 270
	}
};
/** Mixes `hex` with white; `t` is the share of `hex`. */
function tint(hex, t) {
	const n = Number.parseInt(hex.replace("#", ""), 16);
	const ch = (shift) => Math.round(255 - (255 - (n >> shift & 255)) * t);
	return "#" + [
		16,
		8,
		0
	].map((sh) => ch(sh).toString(16).padStart(2, "0")).join("").toUpperCase();
}
/** Rec. 601 luma of a colour, 0-255. */
var luma = (hex) => {
	const n = Number.parseInt(hex.replace("#", "").slice(0, 6), 16);
	return .299 * (n >> 16 & 255) + .587 * (n >> 8 & 255) + .114 * (n & 255);
};
/** Luma below which a fill takes white text. */
var DARK_LUMA = 150;
/** Whether a fill is dark enough to take white text. */
var isDark = (hex) => hex.replace("#", "").length >= 6 && luma(hex) < DARK_LUMA;
/** Text uses the deck's theme body font, so a chart follows its template. */
var THEME_FONT = "+mn-lt";
/** Fill opacities. */
var OPACITY = {
	/** A sankey ribbon, so the ribbons it crosses show through. */
	ribbon: .42,
	/** The share of an accent mixed with white for a tinted cell, and for a stripe. */
	tint: .18,
	stripe: .07
};
/** Stroke weights in points, as Office writes them. */
var STROKE = {
	axis: .75,
	grid: .25,
	trend: 1,
	leader: .5,
	/** Dashed outlines and date lines. */
	heavy: 1.5,
	/** A data series' line in a line chart. */
	series: 1.75
};
/** Spacing. */
var SPACE = {
	/** Outside tick length, in points (Office's default). */
	tick: 4,
	/** Between a tick and its label, between a mark and its label, inside a legend row: em. */
	pad: .25,
	/** Between blocks that stack (axis labels and title, legend and plot, legend rows): em. */
	gap: .5,
	/** A label set farther than this from its anchor hangs on a leader: em. */
	near: 1,
	/** A leader that may run any way (an area's labels) is at most two line heights long: farther out a label no longer reads as its anchor's. em. */
	reach: 2 * LINE_HEIGHT,
	/** A legend swatch's size: em. */
	swatch: .7,
	/** Tick labels stand at least this far apart along their axis: em. */
	tickSpace: 1,
	/** A value-axis break leaves this gap on the axis: em. */
	breakGap: .75,
	/** Between neighbouring bars on a band scale, as a share of the band: a gap of 80% of a bar's width. */
	bandGap: .8 / 1.8,
	/** A Harvey ball's or checkbox's side in a line of text: em. */
	symbol: 1,
	/** A table's rating arrow: one and a half line heights tall. em. */
	rating: 1.5 * LINE_HEIGHT,
	/** A table's tick: one line height tall. em. */
	tickMark: LINE_HEIGHT,
	/** A timeline bar's thickness and a milestone's height: em. */
	bar: .6,
	/** Room round a connector's ends so its arrowhead stays inside its box, in points. */
	connectorEnd: 6,
	/** A bullet's hanging indent: em. */
	bullet: .9,
	/** A table sized to fit leaves this much above and below a row's text, so its rows are double-spaced: em. */
	rowAir: LINE_HEIGHT / 2,
	/** A logo placeholder's width over its height: two wide to one tall. */
	logo: 2,
	/** The side guides together leave the plot at least this share of the box. */
	plotShare: .5
};
/** Text keeps this clearance from other text, in em: more across than down, since a line box already carries leading. */
var CLEARANCE = {
	x: .4,
	y: .1
};
/** Text shrinks in these steps before it is dropped; the floor is the smallest size still read as the chart's text. */
var SHRINK = [
	1,
	.85,
	.7
];
/**
* Label placement costs, in points of distance from the anchor. Hard rules (no overlap, inside the bounds, off
* foreign marks) are not costs.
*/
var LABEL_COST = {
	/** Per step down the candidate preference order: em. */
	rank: .25,
	/** For a label that needs a leader: em. */
	leader: 1,
	/** Per shape step (wrapped, smaller): em. */
	shape: .5
};
/** Office facts and chart defaults that set geometry. */
var OFFICE = {
	/** Office's largest bubble spans this share of the plot's shorter side at bubble scale 100. */
	bubbleDiameter: .25,
	bubbleScaleMax: 300,
	/** The bubble scale for a new chart. */
	bubbleScale: 87,
	/** A pulled-out pie slice moves out by this share of the radius (c:explosion 10). */
	pieExplosion: .1,
	/** A native scatter marker's size in points. */
	markerSize: 7,
	/** The marker size on a line series, in points. */
	lineMarkerSize: 5,
	/** Excel's automatic axis starts at zero unless the data's spread is under this share of its top. */
	zeroShare: 1 / 6,
	/** The master's body text size, which the agenda takes. */
	bodySize: 28,
	/** How far a chevron's point reaches, as a share of its height, so it keeps its angle as it grows. */
	chevronPoint: .18
};
/** Glyphs drawn as strokes, in fractions of their box: a checkbox's tick and cross. */
var GLYPH = {
	tick: [
		{
			x: .2,
			y: .55
		},
		{
			x: .42,
			y: .78
		},
		{
			x: .82,
			y: .25
		}
	],
	/** A block arrow pointing right: a shaft half its height and a head half its length. */
	arrow: [
		{
			x: 0,
			y: .25
		},
		{
			x: .5,
			y: .25
		},
		{
			x: .5,
			y: 0
		},
		{
			x: 1,
			y: .5
		},
		{
			x: .5,
			y: 1
		},
		{
			x: .5,
			y: .75
		},
		{
			x: 0,
			y: .75
		}
	],
	cross: [[{
		x: .25,
		y: .25
	}, {
		x: .75,
		y: .75
	}], [{
		x: .75,
		y: .25
	}, {
		x: .25,
		y: .75
	}]]
};
// src/core/chart/scale.ts
/** Relative slack for comparing computed values. */
var EPS = 1e-9;
var id = (v) => v;
/** The nice step (1, 2, 2.5 or 5 times a power of ten) at least `raw`. */
function niceStep(raw) {
	if (!(raw > 0)) return 1;
	const mag = 10 ** Math.floor(Math.log10(raw));
	const n = raw / mag;
	return (n <= 1.000000001 ? 1 : n <= 2.000000001 ? 2 : n <= 2.500000001 ? 2.5 : n <= 5.000000001 ? 5 : 10) * mag;
}
/** The largest 1, 2 or 5 times a power of ten at most `v` (strictly below it when `below`). */
function niceFloor(v, below = false) {
	const x = below ? v * .999999999 : v * 1.000000001;
	if (!(x > 0)) return 1;
	const mag = 10 ** Math.floor(Math.log10(x));
	return [
		5,
		2,
		1
	].map((m) => m * mag).find((m) => m <= x) ?? mag;
}
/** Decimals that show a step: 2.5 needs one, 0.25 two. */
function stepDecimals(step) {
	for (let d = 0; d < 10; d++) if (Math.abs(Math.round(step * 10 ** d) - step * 10 ** d) < 1e-6) return d;
	return 10;
}
/** How many intervals fit on an axis `len` long when each tick label takes `extent` plus `space` along it. */
var maxIntervals = (len, extent, space) => Math.max(1, Math.floor(len / Math.max(EPS, extent + space)));
var stepsOf = (min, max, step) => {
	const out = [];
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
function fitTicks(make, len, extent, space) {
	const most = (e) => Math.min(8, maxIntervals(len, e, space));
	let d = make(most(0));
	for (let k = most(extent(d)); k >= 1; k--) {
		d = make(k);
		if (len / Math.max(1, d.ticks.length - 1) >= extent(d) + space) break;
	}
	return d;
}
function linear(lo, hi, intervals, opts = {}) {
	if (!(hi > lo)) [lo, hi] = [lo, lo + (Math.abs(lo) || 1)];
	if (opts.zero && lo >= 0 && hi - lo > hi * OFFICE.zeroShare) lo = 0;
	if (opts.min !== void 0 || opts.max !== void 0) {
		const auto = linear(lo, hi, intervals, { step: opts.step });
		const min = opts.min ?? auto.min;
		const max = Math.max(opts.max ?? auto.max, min + EPS);
		const step = opts.step && opts.step > 0 ? opts.step : niceStep((max - min) / intervals);
		return {
			min,
			max,
			ticks: stepsOf(Math.ceil(min / step - 1e-6) * step, max, step),
			decimals: stepDecimals(step),
			t: id
		};
	}
	const step = opts.step && opts.step > 0 ? opts.step : niceStep((hi - lo) / intervals);
	const min = Math.floor(lo / step + 1e-6) * step;
	const max = Math.max(Math.ceil(hi / step - 1e-6) * step, min + step);
	return {
		min,
		max,
		ticks: stepsOf(min, max, step),
		decimals: stepDecimals(step),
		t: id
	};
}
/** A log axis from the decade at or below `lo` to the one at or above `hi`; a single decade also ticks 2 and 5. */
function log(lo, hi, opts = {}) {
	if (!(lo > 0)) lo = hi > 0 ? hi : 1;
	if (!(hi >= lo)) hi = lo;
	const e0 = Math.floor(Math.log10(lo) + EPS);
	const e1 = Math.max(e0 + 1, Math.ceil(Math.log10(hi) - EPS));
	const min = opts.min !== void 0 && opts.min > 0 ? opts.min : 10 ** e0;
	const max = Math.max(opts.max ?? 10 ** e1, min * 10);
	const ticks = [];
	const mult = max / min <= 10.000000001 ? [
		1,
		2,
		5
	] : [1];
	for (let d = 10 ** Math.floor(Math.log10(min) + EPS); d <= max * 1.000000001; d *= 10) for (const m of mult) if (d * m >= min * .999999999 && d * m <= max * 1.000000001) ticks.push(d * m);
	return {
		min,
		max,
		ticks,
		decimals: Math.max(0, -Math.floor(Math.log10(min) + EPS)),
		t: Math.log10,
		log: true
	};
}
/**
* A linear axis cut by a break: nice ticks below `from`, then `to` and the data's top above it. The cut takes
* `gapPt` of an axis `len` long.
*/
function broken(lo, hi, cut, intervals, len, gapPt) {
	const lower = linear(Math.min(lo, cut.from), cut.from, intervals, { zero: true });
	const max = Math.max(cut.to, hi);
	const gap = gapPt * (cut.from - lower.min + (max - cut.to)) / Math.max(EPS, len - gapPt);
	const t = (v) => v <= cut.from ? v : v >= cut.to ? v - (cut.to - cut.from) + gap : cut.from + (v - cut.from) / (cut.to - cut.from) * gap;
	const step = lower.ticks[1] - lower.ticks[0];
	const ticks = [...lower.ticks.filter((v) => v < cut.from - step * 1e-6), ...stepsOf(cut.to, max, step)];
	return {
		...lower,
		max,
		ticks,
		t,
		cut: {
			...cut,
			gap
		}
	};
}
/** Maps a domain onto positions `r0` (at min) to `r1` (at max). */
function scale(d, r0, r1) {
	const t0 = d.t(d.min);
	const t1 = d.t(d.max);
	const k = (r1 - r0) / (t1 - t0 || 1);
	const mapT = (t) => r0 + (t - t0) * k;
	return {
		...d,
		r0,
		r1,
		mapT,
		map: (v) => mapT(d.t(v)),
		invertT: (p) => t0 + (p - r0) / k
	};
}
/** Categories in bands: `inner` is the gap between bands and `outer` the margin at each end, as shares of a step. */
function band(n, r0, r1, inner = SPACE.bandGap, outer = inner / 2) {
	const step = (r1 - r0) / Math.max(EPS, n - inner + 2 * outer);
	const width = step * (1 - inner);
	const start = (i) => r0 + step * (outer + i);
	const centre = (i) => start(i) + width / 2;
	/** A category's whole step, its band and half the gaps beside it: room for its label. */
	const slot = (i) => [centre(i) - step / 2, centre(i) + step / 2];
	return {
		step,
		width,
		start,
		centre,
		slot
	};
}
/** Each point's slot along an axis: halfway to its neighbours (sorted points), as far the other way at the ends. */
function slotsOf(xs, alone) {
	if (xs.length < 2) return xs.map(() => alone);
	return xs.map((x, i) => {
		const a = i > 0 ? (x - xs[i - 1]) / 2 : void 0;
		const b = i < xs.length - 1 ? (xs[i + 1] - x) / 2 : void 0;
		return [x - (a ?? b), x + (b ?? a)];
	});
}
/** One day in milliseconds; dates on a time scale are UTC midnights. */
var DAY_MS = 864e5;
/** A `YYYY-MM-DD` day (or any date Date.parse reads) as its UTC midnight; NaN when absent or unreadable. */
function parseDay(iso) {
	const m = iso && /^(\d{4})-(\d{2})-(\d{2})/.exec(iso.trim());
	return m ? Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : iso ? Date.parse(iso) : NaN;
}
var dayIso = (ms) => new Date(ms).toISOString().slice(0, 10);
/** Coarsest first. */
var TIME_UNITS = [
	"year",
	"quarter",
	"month",
	"week",
	"day"
];
var ymd = (ms) => {
	const d = new Date(ms);
	return [
		d.getUTCFullYear(),
		d.getUTCMonth(),
		d.getUTCDate(),
		d.getUTCDay()
	];
};
var pad2 = (n) => String(n).padStart(2, "0");
/** ISO 8601 week number of a day. */
function isoWeek(ms) {
	const [y, m, d, wd] = ymd(ms);
	const thu = Date.UTC(y, m, d + 3 - (wd + 6) % 7);
	return 1 + Math.floor((thu - Date.UTC(ymd(thu)[0], 0, 1)) / (7 * DAY_MS));
}
/** US week number: weeks start on Sunday and week 1 holds January 1st. */
function usWeek(ms) {
	const jan1 = Date.UTC(ymd(ms)[0], 0, 1);
	return 1 + Math.floor((ms - (jan1 - ymd(jan1)[3] * DAY_MS)) / (7 * DAY_MS));
}
/** The start of the unit holding `ms` and the start of the next one. */
function unitAt(unit, ms, weekStart) {
	const [y, m, d, wd] = ymd(ms);
	if (unit === "year") return [Date.UTC(y, 0, 1), Date.UTC(y + 1, 0, 1)];
	if (unit === "quarter") return [Date.UTC(y, m - m % 3, 1), Date.UTC(y, m - m % 3 + 3, 1)];
	if (unit === "month") return [Date.UTC(y, m, 1), Date.UTC(y, m + 1, 1)];
	if (unit === "day") return [Date.UTC(y, m, d), Date.UTC(y, m, d + 1)];
	const s = Date.UTC(y, m, d - (weekStart === "sunday" ? wd : (wd + 6) % 7));
	const ny = Date.UTC(y + 1, 0, 1);
	const cutAt = weekStart === "sunday" && ny < s + 6048e5 ? ny : s + 7 * DAY_MS;
	const ly = Date.UTC(y, 0, 1);
	return weekStart === "sunday" && s < ly ? [ly, cutAt] : [s, cutAt];
}
function names(unit, start, withYear, weekStart, locale) {
	const [y, m, d] = ymd(start);
	const year = withYear ? [" " + y] : [];
	if (unit === "year") return [String(y), "'" + pad2(y % 100)];
	if (unit === "quarter") return [...year.map((s) => `Q${Math.floor(m / 3) + 1}${s}`), `Q${Math.floor(m / 3) + 1}`];
	if (unit === "month") return [...withYear ? [dateFormat(locale, {
		month: "short",
		year: "numeric"
	}).format(start)] : [], dateFormat(locale, { month: "short" }).format(start)];
	if (unit === "week") return [pad2(weekStart === "sunday" ? usWeek(start) : isoWeek(start))];
	return [String(d)];
}
/**
* The cells of one calendar unit covering [lo, hi), cut to it. With `withYear`, names carry the year first. Month
* names are the `locale`'s (default en-US).
*/
function calendar(unit, lo, hi, opts = {}) {
	const ws = opts.weekStart ?? "sunday";
	const out = [];
	for (let at = lo; at < hi;) {
		const [s, e] = unitAt(unit, at, ws);
		out.push({
			start: Math.max(s, lo),
			end: Math.min(e, hi),
			names: names(unit, s, !!opts.withYear, ws, opts.locale)
		});
		at = e;
	}
	return out;
}
var DURATION = {
	year: 365,
	quarter: 91,
	month: 30,
	week: 7,
	day: 1
};
/**
* A time axis over [lo, hi) drawn `len` long: calendar tiers, coarse to fine. Without `units`, the finest unit is
* the finest whose shortest name, `width(name)` plus `space`, fits a whole cell; above it is the next coarser unit
* (months above days). The top tier carries the year when no tier is years. Ticks are the finest tier's cell starts.
*/
function timeAxis(lo, hi, len, width, space, opts = {}) {
	const perDay = len / Math.max(EPS, (hi - lo) / DAY_MS);
	const fits = (u) => calendar(u, lo, hi, opts).every((c) => width(c.names.at(-1)) + space <= DURATION[u] * perDay);
	const finest = [...TIME_UNITS].reverse().find((u, i, all) => fits(u) || i === all.length - 1);
	const units = opts.units?.length ? TIME_UNITS.filter((u) => opts.units.includes(u)) : finest === "year" ? ["year"] : [finest === "day" ? "month" : TIME_UNITS[TIME_UNITS.indexOf(finest) - 1], finest];
	const withYear = !units.includes("year");
	const tiers = units.map((unit, i) => ({
		unit,
		cells: calendar(unit, lo, hi, {
			...opts,
			withYear: withYear && !i
		})
	}));
	return {
		domain: {
			min: lo,
			max: hi,
			ticks: tiers.at(-1).cells.map((c) => c.start),
			decimals: 0,
			t: id
		},
		tiers
	};
}
// src/core/chart/text.ts
var lineHeight = (size) => size * LINE_HEIGHT;
var em = (size, n) => size * n;
/** The room text of this size keeps from other text, across and down. */
var clearance = (size) => ({
	x: em(size, CLEARANCE.x),
	y: em(size, CLEARANCE.y)
});
/**
* The one text-on-text test: whether two text boxes (each with its font size) stand closer than their clearance, the
* mean of each one's. `slack` forgives that much of it.
*/
function textsMeet(a, sa, b, sb, slack = SLACK) {
	const c = clearance((sa + sb) / 2);
	const gx = Math.max(b.left - right(a), a.left - right(b));
	const gy = Math.max(b.top - bottom(a), a.top - bottom(b));
	return gx < c.x - slack && gy < c.y - slack;
}
var APTOS = [
	203,
	293,
	370,
	537,
	534,
	826,
	643,
	210,
	293,
	293,
	457,
	534,
	286,
	340,
	286,
	339,
	534,
	534,
	534,
	534,
	534,
	534,
	534,
	534,
	534,
	534,
	286,
	286,
	534,
	534,
	534,
	501,
	895,
	589,
	604,
	692,
	686,
	556,
	524,
	708,
	707,
	260,
	331,
	568,
	500,
	790,
	706,
	732,
	577,
	732,
	606,
	566,
	479,
	681,
	585,
	892,
	553,
	540,
	516,
	294,
	339,
	294,
	534,
	460,
	552,
	531,
	561,
	525,
	561,
	527,
	301,
	484,
	551,
	239,
	239,
	487,
	260,
	853,
	551,
	552,
	561,
	561,
	334,
	486,
	323,
	559,
	452,
	721,
	442,
	452,
	438,
	294,
	270,
	294,
	534
];
var APTOS_BOLD = [
	203,
	293,
	420,
	537,
	534,
	841,
	677,
	232,
	293,
	293,
	457,
	534,
	300,
	340,
	300,
	387,
	534,
	534,
	534,
	534,
	534,
	534,
	534,
	534,
	534,
	534,
	300,
	300,
	534,
	534,
	534,
	518,
	900,
	620,
	619,
	707,
	707,
	573,
	537,
	718,
	729,
	294,
	367,
	623,
	512,
	821,
	723,
	737,
	605,
	737,
	634,
	598,
	505,
	696,
	617,
	940,
	599,
	586,
	547,
	337,
	387,
	337,
	534,
	460,
	552,
	552,
	586,
	549,
	586,
	556,
	335,
	511,
	579,
	268,
	268,
	534,
	296,
	889,
	579,
	573,
	586,
	586,
	369,
	516,
	355,
	582,
	494,
	761,
	495,
	494,
	466,
	337,
	270,
	337,
	534
];
var WIDE = {
	"—": 1e3,
	"…": 1e3,
	"•": 350,
	"×": 584,
	"–": 556
};
var SAME_AS = {
	"\xA0": " ",
	" ": " ",
	" ": " ",
	"’": "'",
	"−": "+"
};
var ZERO_WIDTH = /* @__PURE__ */ new Set([
	"‎",
	"‏",
	"؜"
]);
var BREAK = /[ \t\u1680\u2000-\u2006\u2008-\u200a\u205f\u3000]+/;
var hasInline = (text, style) => !!style.inline && text.includes("**");
/** A paragraph's words, each as its runs: `**` toggles bold, and a bold stretch may span words. */
function richWords(para) {
	const words = [];
	let word = [];
	let bold = false;
	for (let i = 0; i < para.length; i++) if (para.startsWith("**", i)) {
		bold = !bold;
		i++;
	} else if (BREAK.test(para[i])) {
		if (word.length) words.push(word);
		word = [];
	} else if (word.at(-1)?.bold === bold) word.at(-1).text += para[i];
	else word.push({
		text: para[i],
		bold
	});
	if (word.length) words.push(word);
	return words;
}
/** Two run lists joined by a space, bold when both sides are; neighbours of one weight merge. */
function joinRuns(a, b) {
	const out = a.map((r) => ({ ...r }));
	const add = (r) => {
		const last = out.at(-1);
		if (last && last.bold === r.bold) last.text += r.text;
		else out.push({ ...r });
	};
	add({
		text: " ",
		bold: !!a.at(-1)?.bold && !!b[0]?.bold
	});
	b.forEach(add);
	return out;
}
var runsWidth = (runs, style) => runs.reduce((w, r) => w + lineWidth(r.text, {
	size: style.size,
	bold: style.bold || r.bold
}), 0);
/** The advance width of one line. */
function lineWidth(text, style) {
	if (hasInline(text, style)) {
		const words = richWords(text);
		return words.length ? runsWidth(words.reduce(joinRuns), style) : 0;
	}
	const table = style.bold ? APTOS_BOLD : APTOS;
	let units = 0;
	for (const c of text) {
		if (ZERO_WIDTH.has(c)) continue;
		const ch = SAME_AS[c] ?? c;
		const code = ch.codePointAt(0);
		units += code >= 32 && code < 127 ? table[code - 32] : WIDE[ch] ?? table[16];
	}
	return units / 1e3 * style.size;
}
var block = (lines, style) => ({
	lines,
	width: Math.max(0, ...lines.map((l) => lineWidth(l, style))),
	height: lines.length * lineHeight(style.size),
	size: style.size
});
/** Rounding slack when a measured width is compared with the room it was sized for. */
var SLACK = 1e-6;
/** Greedy word wrap into `maxWidth`; a word wider than that keeps a line of its own. */
function measure(text, style, maxWidth = 1e400) {
	if (hasInline(text, style)) {
		const runs = [];
		for (const para of text.split(/\r?\n/)) {
			let line = [];
			for (const word of richWords(para)) {
				const next = line.length ? joinRuns(line, word) : word;
				if (line.length && runsWidth(next, style) > maxWidth + 1e-6) {
					runs.push(line);
					line = word;
				} else line = next;
			}
			runs.push(line);
		}
		return {
			lines: runs.map((l) => l.map((r) => r.text).join("")),
			width: Math.max(0, ...runs.map((l) => runsWidth(l, style))),
			height: runs.length * lineHeight(style.size),
			size: style.size,
			runs
		};
	}
	const lines = [];
	for (const para of text.split(/\r?\n/)) {
		let line = "";
		for (const word of para.split(BREAK).filter(Boolean)) {
			const next = line ? line + " " + word : word;
			if (line && lineWidth(next, style) > maxWidth + 1e-6) {
				lines.push(line);
				line = word;
			} else line = next;
		}
		lines.push(line);
	}
	return block(lines, style);
}
/** The widest word of `text`: no wrap goes narrower. */
var longestWord = (text, style) => measure(text, style, 0).width;
/** The narrowest split of `text` into `n` lines at word breaks (n of 1 or 2). */
function balanced(text, style, n) {
	const words = text.split(BREAK).filter(Boolean);
	if (n <= 1 || words.length < n) return n <= 1 ? block([words.join(" ")], style) : null;
	let best = null;
	for (let i = 1; i < words.length; i++) {
		const m = block([words.slice(0, i).join(" "), words.slice(i).join(" ")], style);
		if (!best || m.width < best.width) best = m;
	}
	return best;
}
/** Font sizes to try for text set at `size`: the shrink ladder, never under the minimum. */
var sizesFor = (size) => [...new Set(SHRINK.map((k) => Math.max(6, size * k)))];
/**
* The shapes a label may take, in preference order: one line, then wrapped, at each step of the shrink ladder.
* `rank` counts the steps down.
*/
function labelShapes(text, style) {
	const out = [];
	for (const size of sizesFor(style.size)) for (let n = 1; n <= 2; n++) {
		const m = balanced(text, {
			...style,
			size
		}, n);
		if (m) out.push({
			...m,
			rank: out.length
		});
	}
	return out;
}
/** Font sizes are searched to this step, in points. */
var SIZE_STEP = .5;
/**
* The largest font size from `size` down to MIN_FONT, on a half-point grid, at which `fits` holds; null when none
* does. For a block of text set at one size (a table, an agenda), where the shrink ladder is too coarse. `fits` must
* hold for every size under one that fits.
*/
function largestSize(size, fits) {
	if (fits(size)) return size;
	let lo = 6;
	if (lo >= size || !fits(lo)) return null;
	let hi = size;
	while (hi - lo > SIZE_STEP) {
		const mid = Math.floor((lo + hi) / 2 / SIZE_STEP) * SIZE_STEP;
		if (mid <= lo) break;
		if (fits(mid)) lo = mid;
		else hi = mid;
	}
	return lo;
}
/** The largest step of the shrink ladder at which `text` wraps into `width` with no word broken and at most `maxLines` lines; null when none does. */
function fit$1(text, style, width, maxLines = 1, height = 1e400) {
	for (const size of sizesFor(style.size)) {
		const m = measure(text, {
			...style,
			size
		}, width);
		if (m.width <= width + 1e-6 && m.lines.length <= maxLines && m.height <= height + 1e-6) return m;
	}
	return null;
}
// src/core/chart/scene.ts
/** An invisible rect over the whole scene, so the emitted group spans the frame even where nothing is drawn. */
var frameMark = (width, height) => ({
	kind: "rect",
	role: "frame",
	rect: {
		left: 0,
		top: 0,
		width,
		height
	},
	obstacle: "none"
});
/** Every mark, with groups and native charts opened up. */
function flatten(marks) {
	return marks.flatMap((m) => m.kind === "group" ? flatten(m.marks) : m.kind === "native" ? [m, ...flatten(m.drawn)] : [m]);
}
var obstacleOf = (m) => m.obstacle ?? (m.kind === "line" || m.kind === "path" ? "soft" : "hard");
/** The geometry of a mark, as shapes. */
function shapesOf(m) {
	switch (m.kind) {
		case "rect":
		case "text": {
			const r = m.kind === "rect" ? m.rect : m.box;
			const a = (m.rotation ?? 0) * Math.PI / 180;
			const [c, s] = [Math.abs(Math.cos(a)), Math.abs(Math.sin(a))];
			const [w, h] = [r.width * c + r.height * s, r.width * s + r.height * c];
			return [{
				kind: "rect",
				rect: {
					left: r.left + (r.width - w) / 2,
					top: r.top + (r.height - h) / 2,
					width: w,
					height: h
				}
			}];
		}
		case "disc": return [{
			kind: "disc",
			disc: m.disc
		}];
		case "marker": return [{
			kind: "disc",
			disc: {
				...m.at,
				r: m.size / 2
			}
		}];
		case "line": return [{
			kind: "segment",
			seg: m.seg
		}];
		case "path":
			if (m.fill) return [{
				kind: "polygon",
				points: m.points
			}];
			return m.points.slice(1).map((p, i) => ({
				kind: "segment",
				seg: [m.points[i], p]
			}));
		default: return [];
	}
}
/** A mark moved by (dx, dy). */
function translate(m, dx, dy) {
	const p = (q) => ({
		x: q.x + dx,
		y: q.y + dy
	});
	const r = (q) => ({
		...q,
		left: q.left + dx,
		top: q.top + dy
	});
	switch (m.kind) {
		case "rect": return {
			...m,
			rect: r(m.rect)
		};
		case "text": return {
			...m,
			box: r(m.box)
		};
		case "disc": return {
			...m,
			disc: {
				...m.disc,
				...p(m.disc)
			}
		};
		case "marker": return {
			...m,
			at: p(m.at)
		};
		case "line": return {
			...m,
			seg: [p(m.seg[0]), p(m.seg[1])]
		};
		case "path": return {
			...m,
			points: m.points.map(p)
		};
		case "native": return {
			...m,
			plot: r(m.plot),
			drawn: m.drawn.map((d) => translate(d, dx, dy))
		};
		case "group": return {
			...m,
			marks: m.marks.map((d) => translate(d, dx, dy))
		};
	}
}
/** A line mark cut where it would cross `rects`. An arrowhead marks the line's end, so only the piece that keeps that end keeps it. */
function cutLine(m, rects) {
	const end = m.seg[1];
	return cutSegment(m.seg, rects).map((seg) => {
		const keepsEnd = seg[1].x === end.x && seg[1].y === end.y;
		return {
			...m,
			seg,
			stroke: m.stroke.arrow && !keepsEnd ? {
				...m.stroke,
				arrow: false
			} : m.stroke
		};
	});
}
// src/core/chart/layout.ts
var TOLERANCE = .01;
/**
* Docks guides around the plot. Each side's margin only grows from round to round, so the solve cannot oscillate
* (tick labels thinning out on a smaller plot would otherwise flip it back) and ends with every guide fitting.
*/
function dock(box, guides, gap) {
	let plot = box;
	const margin = {
		left: 0,
		right: 0,
		top: 0,
		bottom: 0
	};
	let out = {
		plot,
		slots: guides.map(() => box)
	};
	for (let round = 0; round < 32; round++) {
		const sizes = guides.map((g) => Math.max(0, g.size(plot)));
		const offsets = [];
		const edge = {
			left: 0,
			right: 0,
			top: 0,
			bottom: 0
		};
		for (const side of [
			"left",
			"right",
			"top",
			"bottom"
		]) {
			const layers = [...new Set(guides.filter((g) => g.side === side).map((g) => g.layer ?? 0))].sort((a, b) => a - b);
			let at = 0;
			for (const layer of layers) {
				const members = guides.flatMap((g, i) => g.side === side && (g.layer ?? 0) === layer ? [i] : []);
				const thick = Math.max(...members.map((i) => sizes[i]));
				if (thick <= 0) continue;
				if (at > 0) at += gap;
				for (const i of members) offsets[i] = at;
				at += thick;
			}
			edge[side] = at;
		}
		guides.forEach((g, i) => {
			const [a, b] = g.overhang?.(plot) ?? [0, 0];
			if (g.side === "top" || g.side === "bottom") {
				edge.left = Math.max(edge.left, a);
				edge.right = Math.max(edge.right, b);
			} else {
				edge.top = Math.max(edge.top, a);
				edge.bottom = Math.max(edge.bottom, b);
			}
			offsets[i] ??= 0;
		});
		let grew = 0;
		for (const side of [
			"left",
			"right",
			"top",
			"bottom"
		]) {
			grew = Math.max(grew, edge[side] - margin[side]);
			edge[side] = margin[side] = Math.max(margin[side], edge[side]);
		}
		const next = rectAt(box.left + edge.left, box.top + edge.top, Math.max(1, box.width - edge.left - edge.right), Math.max(1, box.height - edge.top - edge.bottom));
		out = {
			plot: next,
			slots: guides.map((g, i) => {
				const o = offsets[i];
				const s = sizes[i];
				if (g.side === "left") return rectAt(next.left - o - s, next.top, s, next.height);
				if (g.side === "right") return rectAt(next.left + next.width + o, next.top, s, next.height);
				if (g.side === "top") return rectAt(next.left, next.top - o - s, next.width, s);
				return rectAt(next.left, next.top + next.height + o, next.width, s);
			})
		};
		plot = next;
		if (grew < TOLERANCE && round > 0) break;
	}
	return out;
}
var sum$4 = (xs) => xs.reduce((a, b) => a + b, 0);
/**
* Sizes tracks into `room`. When the wants fit, the spare room goes to the tracks by `grow` (and stays unused when
* none grows). When they do not, each keeps its min and the rest is shared max-min fairly over the slacks (want - min):
* a track wanting little keeps it all, the large ones split what is left. Under the mins all scale down, so a caller
* that needs every min checks `fitsTracks` first.
*/
function tracks(ts, room) {
	const want = sum$4(ts.map((t) => t.want));
	const min = sum$4(ts.map((t) => t.min));
	if (want <= room) {
		const g = sum$4(ts.map((t) => t.grow ?? 0));
		return ts.map((t) => t.want + (g > 0 ? (room - want) * (t.grow ?? 0) / g : 0));
	}
	if (min >= room) return ts.map((t) => min > 0 ? t.min * room / min : room / ts.length);
	const slack = ts.map((t) => Math.max(0, t.want - t.min));
	const share = slack.map(() => 0);
	let left = room - min;
	const order = slack.map((_s, i) => i).sort((i, j) => slack[i] - slack[j]);
	order.forEach((i, n) => {
		share[i] = Math.min(slack[i], left / (order.length - n));
		left -= share[i];
	});
	return ts.map((t, i) => t.min + share[i]);
}
/** Whether every track's min fits in `room`. */
var fitsTracks = (ts, room) => sum$4(ts.map((t) => t.min)) <= room + TOLERANCE;
/** Where each of `sizes` starts when they are laid end to end from `start`, `gap` apart. */
function offsets(sizes, start = 0, gap = 0) {
	let at = start;
	return sizes.map((s) => {
		const o = at;
		at += s + gap;
		return o;
	});
}
/** The largest k at which every reach fits in `room` (0 when even k = 0 does not fit). */
function fitReach(reaches, room) {
	let k = 1e400;
	for (const { a, b } of reaches) {
		if (b > room) return 0;
		if (a > 0) k = Math.min(k, (room - b) / a);
	}
	return Number.isFinite(k) ? k : 0;
}
/** The largest k at which everything reaching back (`lo`) and forward (`hi`) from one anchor fits in `room` together. */
var fitSpan = (lo, hi, room) => fitReach(lo.flatMap((p) => hi.map((q) => ({
	a: p.a + q.a,
	b: p.b + q.b
}))), room);
/** How far the farthest of `reaches` gets at k. */
var reachAt = (reaches, k) => Math.max(0, ...reaches.map((r) => r.a * k + r.b));
// src/core/chart/point-labels.ts
var RADIAL_FAST = {
	rays: 128,
	passes: 3,
	chainSteps: 14,
	queue: 5,
	branch: 4,
	compaction: 3,
	ejectRays: 64,
	swaps: 40,
	swapTries: 10,
	turns: 3,
	halvings: 7,
	pad: {
		x: 0,
		y: 0
	},
	leaderAfter: 0
};
/** Search shape, in units of `unit` (the C++ values over its 12 pt label height). */
var TUNE = {
	/** Clearance kept between things that must not meet, so the exact checks agree with the ray search. */
	clear: 1e-4,
	/** Neighbourhood of the density that orders the labels (most crowded first). */
	sigma: 3.75,
	/** Softens the push of near neighbours on a point's outward direction. */
	soften: .83,
	/** How much the first pass prefers rays pointing away from the crowd. */
	outward: 1 / 6,
	/** Ejection tries a spot this far beyond a ray's first free one, for room to grow into. */
	reach: 2,
	/** Ejection spots on one ray closer than this are the same spot. */
	distinct: 1 / 6,
	/** Compaction swaps and polishes only leaders longer than this, for gains larger than it. */
	settle: 1 / 24
};
/** Ejection chains: how many labels one step may evict, for how many steps, and how much each eviction makes a label costlier to evict again. */
var CHAIN = {
	wide: 2,
	wideSteps: 4,
	history: .15
};
/** Weight of the distance from point to box centre: only breaks ties between spots with equal gaps. */
var TIE = .001;
/**
* The free part of a ray: sorted disjoint intervals [a0, b0), [a1, b1), ... as ends in `at[0..len)`, cut in place;
* `spare` is the buffer the next cut writes into.
*/
var FreeSet = class {
	at = /* @__PURE__ */ new Float64Array(16);
	spare = /* @__PURE__ */ new Float64Array(16);
	len = 0;
	load(src, from, to) {
		if (this.at.length < to - from) [this.at, this.spare] = [new Float64Array(2 * (to - from)), new Float64Array(2 * (to - from))];
		for (let k = from; k < to; k++) this.at[k - from] = src[k];
		this.len = to - from;
	}
	/** Removes [a, b) from the set. */
	cut(a, b) {
		const s = this.at;
		const n = this.len;
		if (!(a < b) || !n || b <= s[0] || a >= s[n - 1]) return;
		if (this.spare.length < n + 2) this.spare = new Float64Array(2 * n + 2);
		const o = this.spare;
		let m = 0;
		for (let k = 0; k < n; k += 2) {
			const p = s[k];
			const q = s[k + 1];
			if (q <= a || p >= b) o[m++] = p, o[m++] = q;
			else {
				if (p < a) o[m++] = p, o[m++] = a;
				if (q > b) o[m++] = b, o[m++] = q;
			}
		}
		this.spare = s;
		this.at = o;
		this.len = m;
	}
	/** The free set's first point; Infinity when empty. */
	first() {
		return this.len ? this.at[0] : 1e400;
	}
	/** The free set's last point; -Infinity when empty. */
	last() {
		return this.len ? this.at[this.len - 1] : -1e400;
	}
};
var T0 = 0;
var T1 = 0;
/** Narrows [T0, T1] so that o + t d lies strictly between lo and hi; false when nothing is left. */
function slab(o, d, lo, hi) {
	if (!(lo < hi)) return false;
	if (Math.abs(d) < 1e-9) return o > lo && o < hi;
	const a = (lo - o) / d;
	const b = (hi - o) / d;
	T0 = Math.max(T0, Math.min(a, b));
	T1 = Math.min(T1, Math.max(a, b));
	return T0 < T1;
}
/** Where p + t d is inside the box [x0, x1] x [y0, y1]. */
function rayRect(px, py, dx, dy, x0, y0, x1, y1) {
	T0 = -1e400;
	T1 = 1e400;
	return slab(px, dx, x0, x1) && slab(py, dy, y0, y1);
}
/** Where p + t d is inside a disc (d of unit length). */
function rayDisc(px, py, dx, dy, cx, cy, r) {
	const fx = px - cx;
	const fy = py - cy;
	const b = fx * dx + fy * dy;
	const q = b * b - (fx * fx + fy * fy - r * r);
	if (q <= 0) return false;
	T0 = -b - Math.sqrt(q);
	T1 = -b + Math.sqrt(q);
	return true;
}
/** Where a box of half sizes hw x hh centred at p + t d meets the segment ab: the ray against their Minkowski sum. */
function raySegBox(px, py, dx, dy, ax, ay, bx, by, hw, hh) {
	if (!rayRect(px, py, dx, dy, Math.min(ax, bx) - hw, Math.min(ay, by) - hh, Math.max(ax, bx) + hw, Math.max(ay, by) + hh)) return false;
	const nx = ay - by;
	const ny = bx - ax;
	if (Math.hypot(nx, ny) < 1e-9) return true;
	const rad = Math.abs(nx) * hw + Math.abs(ny) * hh;
	return slab((px - ax) * nx + (py - ay) * ny, dx * nx + dy * ny, -rad, rad);
}
/** The first t >= from where p + t d crosses the segment ab; Infinity when it misses. */
function raySegHit(px, py, dx, dy, ax, ay, bx, by, from) {
	const sx = bx - ax;
	const sy = by - ay;
	const den = dx * sy - dy * sx;
	if (Math.abs(den) < 1e-9) return 1e400;
	const t = ((ax - px) * sy - (ay - py) * sx) / den;
	const u = ((ax - px) * dy - (ay - py) * dx) / den;
	return t >= from && u >= 0 && u <= 1 ? t : 1e400;
}
/** Where a box of half sizes hw x hh centred at p + t d meets a shape. */
function boxHit(s, p, d, hw, hh) {
	if (s.kind === "rect") {
		const r = s.rect;
		return rayRect(p.x, p.y, d.x, d.y, r.left - hw, r.top - hh, r.left + r.width + hw, r.top + r.height + hh);
	}
	if (s.kind === "segment") {
		const [a, b] = s.seg;
		return raySegBox(p.x, p.y, d.x, d.y, a.x, a.y, b.x, b.y, hw, hh);
	}
	return rayRounded(p.x, p.y, d.x, d.y, s.disc.x, s.disc.y, hw, hh, s.disc.r);
}
/**
* Where p + t d is inside the box of half sizes hw x hh at (x, y) grown by r (a rounded box). The ray enters and leaves
* through the bounding box; where that is in a corner square, through the corner's disc, and missing that disc means
* missing the shape (the shape is convex and the disc covers the corner square's inner edges).
*/
function rayRounded(px, py, dx, dy, x, y, hw, hh, r) {
	if (Math.abs((x - px) * dy - (y - py) * dx) >= r + hw * Math.abs(dy) + hh * Math.abs(dx)) return false;
	if (!rayRect(px, py, dx, dy, x - hw - r, y - hh - r, x + hw + r, y + hh + r)) return false;
	let lo = T0;
	let hi = T1;
	let qx = px + dx * lo - x;
	let qy = py + dy * lo - y;
	if (Math.abs(qx) > hw && Math.abs(qy) > hh) {
		if (!rayDisc(px, py, dx, dy, x + Math.sign(qx) * hw, y + Math.sign(qy) * hh, r)) return false;
		lo = T0;
	}
	qx = px + dx * hi - x;
	qy = py + dy * hi - y;
	if (Math.abs(qx) > hw && Math.abs(qy) > hh) {
		if (!rayDisc(px, py, dx, dy, x + Math.sign(qx) * hw, y + Math.sign(qy) * hh, r)) return false;
		hi = T1;
	}
	T0 = lo;
	T1 = hi;
	return lo < hi;
}
/** The first t >= from where p + t d is on a shape grown by m; Infinity when the ray misses it. */
function lineHit(s, p, d, from, m) {
	if (s.kind === "segment") {
		const [a, b] = s.seg;
		return raySegHit(p.x, p.y, d.x, d.y, a.x, a.y, b.x, b.y, from);
	}
	return boxHit(s, p, d, m, m) && T1 > from ? Math.max(T0, from) : 1e400;
}
/** Whether the segment ab meets the box (left, top, width, height): `segmentMeetsRect` without allocating. */
function segBox(ax, ay, bx, by, l, t, w, h) {
	if (!(Number.isFinite(ax) && Number.isFinite(ay) && Number.isFinite(bx) && Number.isFinite(by))) return false;
	const dx = bx - ax;
	const dy = by - ay;
	let t0 = 0;
	let t1 = 1;
	const clip = (p, q) => {
		if (p === 0) return q >= 0;
		if (p < 0) t0 = Math.max(t0, q / p);
		else t1 = Math.min(t1, q / p);
		return true;
	};
	if (!clip(-dx, ax - l) || !clip(dx, l + w - ax) || !clip(-dy, ay - t) || !clip(dy, t + h - ay)) return false;
	return !(t1 - t0 < 1e-9);
}
/** Whether a shape meets a box: `shapeMeetsRect` for the shapes the solver sees, without allocating. */
function meetsBox(s, b) {
	if (s.kind === "rect") return rectsMeet(s.rect, b);
	if (s.kind === "segment") return segBox(s.seg[0].x, s.seg[0].y, s.seg[1].x, s.seg[1].y, b.left, b.top, b.width, b.height);
	const { x, y, r } = s.disc;
	return Math.hypot(Math.max(b.left, Math.min(x, b.left + b.width)) - x, Math.max(b.top, Math.min(y, b.top + b.height)) - y) < r;
}
/** Whether a shape meets a leader: `shapeMeetsSegment` for the shapes the solver sees. */
function meetsSegment(s, seg) {
	if (s.kind === "rect") return segBox(seg[0].x, seg[0].y, seg[1].x, seg[1].y, s.rect.left, s.rect.top, s.rect.width, s.rect.height);
	if (s.kind === "segment") return segmentsCross(seg, s.seg);
	return segmentMeetsDisc(seg, s.disc);
}
/** A shape's bounding circle, to skip rays that cannot reach it. */
function circleOf(s) {
	if (s.kind === "disc") return s.disc;
	if (s.kind === "rect") {
		const r = s.rect;
		return {
			x: r.left + r.width / 2,
			y: r.top + r.height / 2,
			r: Math.hypot(r.width, r.height) / 2
		};
	}
	const [a, b] = s.seg;
	return {
		x: (a.x + b.x) / 2,
		y: (a.y + b.y) / 2,
		r: Math.hypot(b.x - a.x, b.y - a.y) / 2
	};
}
/** The distance from p to a shape: a lower bound on how far along any ray it can be met. */
function distTo(s, p) {
	if (s.kind === "disc") return Math.hypot(s.disc.x - p.x, s.disc.y - p.y) - s.disc.r;
	if (s.kind === "rect") {
		const r = s.rect;
		return Math.hypot(Math.max(r.left - p.x, 0, p.x - r.left - r.width), Math.max(r.top - p.y, 0, p.y - r.top - r.height));
	}
	const [a, b] = s.seg;
	const ex = b.x - a.x;
	const ey = b.y - a.y;
	const len2 = ex * ex + ey * ey;
	const k = len2 > 0 ? Math.max(0, Math.min(1, ((p.x - a.x) * ex + (p.y - a.y) * ey) / len2)) : 0;
	return Math.hypot(a.x + k * ex - p.x, a.y + k * ey - p.y);
}
/** A circle around a spot's box and leader. */
function ringOf(p) {
	const b = p.box;
	let [x0, y0, x1, y1] = [
		b.left,
		b.top,
		right(b),
		bottom(b)
	];
	for (const q of p.leader ?? []) [x0, y0, x1, y1] = [
		Math.min(x0, q.x),
		Math.min(y0, q.y),
		Math.max(x1, q.x),
		Math.max(y1, q.y)
	];
	return {
		x: (x0 + x1) / 2,
		y: (y0 + y1) / 2,
		r: Math.hypot(x1 - x0, y1 - y0) / 2
	};
}
var apart = (a, b) => (a.x - b.x) ** 2 + (a.y - b.y) ** 2 > (a.r + b.r) ** 2;
/** Fewer soft crossings first, then the lower score. */
var better$1 = (a, b) => a.soft - b.soft || a.score - b.score;
/**
* Places a label for each point inside `frame`, clear of the obstacles, each other's boxes and leaders. Returns one
* placement per label, null for a label left out. Deterministic: ties break on input order.
*/
function placePoints(labels, obstacles, frame, options = {}) {
	const o = {
		...RADIAL_FAST,
		...options
	};
	const [hx, hy] = [o.pad.x / 2, o.pad.y / 2];
	const hr = (hx + hy) / 2;
	const out = (r, k) => rectAt(r.left - k * hx, r.top - k * hy, r.width + 2 * k * hx, r.height + 2 * k * hy);
	const grow = (s) => s.kind === "disc" ? {
		kind: "disc",
		disc: {
			...s.disc,
			r: s.disc.r + hr
		}
	} : s.kind === "rect" ? {
		kind: "rect",
		rect: out(s.rect, 1)
	} : s;
	if (hx > 0 || hy > 0) return solve$2(labels.map((l) => ({
		...l,
		at: {
			...l.at,
			r: l.at.r + hr
		},
		width: l.width + o.pad.x,
		height: l.height + o.pad.y
	})), obstacles.map((b) => ({
		...b,
		shape: grow(b.shape)
	})), out(frame, 1), o).map((p) => p && {
		...p,
		box: out(p.box, -1)
	});
	return solve$2(labels, obstacles, frame, o);
}
function solve$2(labels, obstacles, frame, o) {
	const n = labels.length;
	const R = o.rays;
	const u = o.unit ?? labels.map((l) => l.height).sort((a, b) => a - b)[n >> 1] ?? 1;
	const m = TUNE.clear * u;
	const step = 2 * Math.PI / R;
	const dirs = Array.from({ length: R }, (_x, j) => ({
		x: Math.cos(j * step),
		y: Math.sin(j * step)
	}));
	const obs = [...labels.map((l, i) => ({
		shape: {
			kind: "disc",
			disc: l.at
		},
		hard: true,
		owner: i,
		c: l.at
	})), ...obstacles.map((b) => ({
		...b,
		owner: -1,
		c: circleOf(b.shape)
	}))];
	const owns = (i, b) => b.owner === i || b.key !== void 0 && b.key === labels[i].key;
	const hw = labels.map((l) => l.width / 2 + m);
	const hh = labels.map((l) => l.height / 2 + m);
	const reach = labels.map((_l, i) => Math.hypot(hw[i], hh[i]));
	const sigma2 = 2 * (TUNE.sigma * u) ** 2;
	const soften2 = (TUNE.soften * u) ** 2;
	const density = labels.map((a) => labels.reduce((s, b) => s + Math.exp(-((a.at.x - b.at.x) ** 2 + (a.at.y - b.at.y) ** 2) / sigma2), -1));
	const out = labels.map((a, i) => {
		let [vx, vy] = [0, 0];
		labels.forEach((b, k) => {
			const [dx, dy] = [a.at.x - b.at.x, a.at.y - b.at.y];
			if (k === i || dx * dx + dy * dy < 1e-9) return;
			vx += dx / (dx * dx + dy * dy + soften2);
			vy += dy / (dx * dx + dy * dy + soften2);
		});
		const len = Math.hypot(vx, vy);
		return len > 1e-9 ? {
			x: vx / len,
			y: vy / len
		} : {
			x: 1,
			y: 0
		};
	});
	const px = Float64Array.from(labels, (l) => l.at.x);
	const py = Float64Array.from(labels, (l) => l.at.y);
	const pr = Float64Array.from(labels, (l) => l.at.r);
	const dx = Float64Array.from(dirs, (d) => d.x);
	const dy = Float64Array.from(dirs, (d) => d.y);
	const hardSet = new FreeSet();
	const clearSet = new FreeSet();
	let rayLo = 0;
	let rayHi = 0;
	const rayRange = (i, cx, cy, cr) => {
		const dist = Math.hypot(cx - px[i], cy - py[i]);
		const rs = cr + reach[i] + m;
		if (dist <= rs) return void (rayLo = 0, rayHi = R - 1);
		const mid = Math.atan2(cy - py[i], cx - px[i]) / step;
		const half = Math.asin(rs / dist) / step + 1;
		rayLo = Math.floor(mid - half);
		rayHi = Math.ceil(mid + half);
	};
	/**
	* rayRange for a box (x0, y0)-(x1, y1): the rays along which label i's box (its half sizes include the clearance)
	* can meet it, which is the angle the box grown by those half sizes spans as seen from the point.
	*/
	const rayRangeBox = (i, x0, y0, x1, y1) => {
		const gx = hw[i];
		const gy = hh[i];
		const [x, y] = [px[i], py[i]];
		if (x > x0 - gx && x < x1 + gx && y > y0 - gy && y < y1 + gy) return void (rayLo = 0, rayHi = R - 1);
		const mid = Math.atan2((y0 + y1) / 2 - y, (x0 + x1) / 2 - x);
		let lo = 0;
		let hi = 0;
		for (const cx of [x0 - gx, x1 + gx]) for (const cy of [y0 - gy, y1 + gy]) {
			let a = Math.atan2(cy - y, cx - x) - mid;
			a -= 2 * Math.PI * Math.round(a / (2 * Math.PI));
			lo = Math.min(lo, a);
			hi = Math.max(hi, a);
		}
		rayLo = Math.floor((mid + lo) / step) - 1;
		rayHi = Math.ceil((mid + hi) / step) + 1;
		if (rayHi - rayLo >= R) [rayLo, rayHi] = [0, R - 1];
	};
	/** The rays of label i that can meet an obstacle. */
	const obsRays = (i, b) => {
		const s = b.shape;
		if (s.kind === "rect") return rayRangeBox(i, s.rect.left, s.rect.top, right(s.rect), bottom(s.rect));
		if (s.kind === "segment") {
			const [a, c] = s.seg;
			return rayRangeBox(i, Math.min(a.x, c.x), Math.min(a.y, c.y), Math.max(a.x, c.x), Math.max(a.y, c.y));
		}
		const { x, y, r } = s.disc;
		rayRangeBox(i, x - r, y - r, x + r, y + r);
	};
	const off = new Int32Array(2 * n * R + 1);
	const ends = [];
	const frameIv = /* @__PURE__ */ new Float64Array(2);
	const rayHard = dirs.map(() => new FreeSet());
	const rayClear = dirs.map(() => new FreeSet());
	const done = new Uint8Array(R);
	const obsOrder = obs.map((_b, k) => k);
	const obsDist = new Float64Array(obs.length);
	for (let i = 0; i < n; i++) {
		const p = labels[i].at;
		const far = reach[i] + m;
		obs.forEach((b, k) => obsDist[k] = distTo(b.shape, p));
		obsOrder.sort((a, b) => obsDist[a] - obsDist[b] || a - b);
		let open = R;
		for (let j = 0; j < R; j++) {
			const d = dirs[j];
			const inFrame = rayRect(p.x, p.y, d.x, d.y, frame.left + hw[i], frame.top + hh[i], right(frame) - hw[i], bottom(frame) - hh[i]) && T1 > 0;
			[frameIv[0], frameIv[1]] = [Math.max(0, T0), T1];
			rayHard[j].load(frameIv, 0, inFrame ? 2 : 0);
			rayClear[j].load(frameIv, 0, inFrame ? 2 : 0);
			done[j] = inFrame ? 0 : 1;
			if (!inFrame) open--;
		}
		for (let e = 0; e < obsOrder.length && open > 0; e++) {
			const k = obsOrder[e];
			const b = obs[k];
			const hard = b.hard && !owns(i, b);
			obsRays(i, b);
			for (let r = rayLo; r <= Math.min(rayHi, rayLo + R - 1); r++) {
				const j = (r % R + R) % R;
				if (done[j]) continue;
				const hs = rayHard[j];
				const cs = rayClear[j];
				if (obsDist[k] > hs.last() + far) {
					done[j] = 1;
					open--;
					continue;
				}
				const d = dirs[j];
				if (!boxHit(b.shape, p, d, hw[i], hh[i])) continue;
				cs.cut(T0, T1);
				if (b.hard) hs.cut(T0, T1);
				if (!hard) continue;
				const t = lineHit(b.shape, p, d, p.r, m);
				hs.cut(t, 1e400);
				cs.cut(t, 1e400);
				if (!hs.len) done[j] = 1, open--;
			}
		}
		for (let j = 0; j < R; j++) for (const set of [rayHard[j], rayClear[j]]) {
			for (let k = 0; k < set.len; k++) ends.push(set.at[k]);
			off[2 * (i * R + j) + (set === rayHard[j] ? 1 : 2)] = ends.length;
		}
	}
	const baseIv = Float64Array.from(ends);
	/** The first point of label i's static hard (kind 0) or clear (kind 1) set on ray j; Infinity when empty. */
	const baseFirst = (i, j, kind) => {
		const q = 2 * (i * R + j) + kind;
		return off[q + 1] > off[q] ? baseIv[off[q]] : 1e400;
	};
	/** Label i's spot with its centre at t along d. */
	const at = (i, ray, d, t) => {
		const { at: p, width, height } = labels[i];
		const box = rectAt(p.x + d.x * t - width / 2, p.y + d.y * t - height / 2, width, height);
		const q = nearestIn(box, p);
		const gap = Math.max(0, Math.hypot(q.x - p.x, q.y - p.y) - p.r);
		const e = Math.min(Math.abs(d.x) > 1e-9 ? width / 2 / Math.abs(d.x) : 1e400, Math.abs(d.y) > 1e-9 ? height / 2 / Math.abs(d.y) : 1e400);
		return {
			ray,
			d,
			t,
			box,
			gap,
			leader: gap > Math.max(o.leaderAfter, m) ? [{
				x: p.x + d.x * p.r,
				y: p.y + d.y * p.r
			}, {
				x: p.x + d.x * (t - e),
				y: p.y + d.y * (t - e)
			}] : null,
			soft: 0,
			score: gap + TIE * t
		};
	};
	let mayCross = false;
	/** The nearest spot on ray j at the first point of a clear set, else of a hard set once spots over soft obstacles are open. */
	const first = (i, j, clear, hard) => clear < 1e400 ? at(i, j, dirs[j], clear) : mayCross && hard < 1e400 ? overSoft(i, at(i, j, dirs[j], hard)) : null;
	const order = (crowdedLast) => labels.map((_l, i) => i).sort((a, b) => (crowdedLast ? density[a] - density[b] : density[b] - density[a]) || a - b);
	const pos = labels.map(() => null);
	const ring = labels.map((l) => l.at);
	const ringX = new Float64Array(n);
	const ringY = new Float64Array(n);
	const ringR = new Float64Array(n);
	const box = new Float64Array(4 * n);
	const lead = new Float64Array(4 * n);
	const led = new Uint8Array(n);
	const put = (i, p) => {
		nearFor = -1;
		pos[i] = p;
		const c = ring[i] = ringOf(p);
		[ringX[i], ringY[i], ringR[i]] = [
			c.x,
			c.y,
			c.r
		];
		[box[4 * i], box[4 * i + 1], box[4 * i + 2], box[4 * i + 3]] = [
			p.box.left,
			p.box.top,
			p.box.width,
			p.box.height
		];
		led[i] = p.leader ? 1 : 0;
		if (p.leader) [lead[4 * i], lead[4 * i + 1], lead[4 * i + 2], lead[4 * i + 3]] = [
			p.leader[0].x,
			p.leader[0].y,
			p.leader[1].x,
			p.leader[1].y
		];
	};
	/** Whether placed label k's ring can meet label i's box or leader anywhere along ray j. */
	const nearRayOf = (i, j, k) => {
		const ex = ringX[k] - px[i];
		const ey = ringY[k] - py[i];
		const along = ex * dx[j] + ey * dy[j];
		const r = ringR[k] + reach[i] + m;
		return along > -r ? Math.abs(ex * dy[j] - ey * dx[j]) < r : ex * ex + ey * ey < r * r;
	};
	/**
	* Cuts what placed label k blocks on ray j of label i out of the free sets: the spots where the boxes meet, where
	* the box meets k's leader and, with `tails`, every spot past where i's leader would cross k's box or leader.
	*/
	const cutPlaced = (i, j, k, hard, clear, tails) => {
		const x = px[i];
		const y = py[i];
		const ux = dx[j];
		const uy = dy[j];
		const w = hw[i];
		const h = hh[i];
		const l = box[4 * k];
		const t = box[4 * k + 1];
		const bw = box[4 * k + 2];
		const bh = box[4 * k + 3];
		if (!rayRect(x, y, ux, uy, l - w, t - h, l + bw + w, t + bh + h)) return cutLeader(i, j, k, hard, clear, tails);
		clear?.cut(T0, T1), hard?.cut(T0, T1);
		if (tails && rayRect(x, y, ux, uy, l - m, t - m, l + bw + m, t + bh + m) && T1 > pr[i]) {
			const from = Math.max(T0, pr[i]);
			hard?.cut(from, 1e400), clear?.cut(from, 1e400);
		}
		cutLeader(i, j, k, hard, clear, tails);
	};
	const cutLeader = (i, j, k, hard, clear, tails) => {
		if (!led[k]) return;
		const x = px[i];
		const y = py[i];
		const ux = dx[j];
		const uy = dy[j];
		const w = hw[i];
		const h = hh[i];
		const ax = lead[4 * k];
		const ay = lead[4 * k + 1];
		const bx = lead[4 * k + 2];
		const by = lead[4 * k + 3];
		if (raySegBox(x, y, ux, uy, ax, ay, bx, by, w, h)) clear?.cut(T0, T1), hard?.cut(T0, T1);
		if (tails) {
			const from = raySegHit(x, y, ux, uy, ax, ay, bx, by, pr[i]);
			hard?.cut(from, 1e400), clear?.cut(from, 1e400);
		}
	};
	const take = (i) => {
		nearFor = -1;
		pos[i] = null;
	};
	const placedCount = () => pos.filter(Boolean).length;
	const byDist = [];
	const dist = new Float64Array(n);
	const kLo = new Int32Array(n);
	const kSpan = new Int32Array(n);
	let nearFor = -1;
	const gather = (i) => {
		if (nearFor === i) return;
		nearFor = i;
		byDist.length = 0;
		for (let k = 0; k < n; k++) {
			if (k === i || !pos[k]) continue;
			byDist.push(k);
			dist[k] = Math.hypot(ringX[k] - px[i], ringY[k] - py[i]) - ringR[k];
			rayRange(i, ringX[k], ringY[k], ringR[k]);
			kLo[k] = (rayLo % R + R) % R;
			kSpan[k] = Math.min(R - 1, rayHi - rayLo);
		}
		byDist.sort((a, b) => dist[a] - dist[b] || a - b);
	};
	/** Whether gathered label k's ring can reach ray j. */
	const onRay = (j, k) => (j - kLo[k] + R) % R <= kSpan[k];
	/** Label i's nearest spot on ray j once the placed labels are cut out of its free sets, `w` favouring rays away from the crowd. */
	const spotOnRay = (i, j, w) => {
		const q = 2 * (i * R + j);
		clearSet.load(baseIv, off[q + 1], off[q + 2]);
		const hard = mayCross ? hardSet : null;
		hard?.load(baseIv, off[q], off[q + 1]);
		const far = reach[i] + m;
		for (const k of byDist) {
			if (dist[k] > Math.max(clearSet.last(), hard ? hard.last() : -1e400) + far) break;
			if (!onRay(j, k) || !nearRayOf(i, j, k)) continue;
			cutPlaced(i, j, k, hard, clearSet, true);
			if (!clearSet.len && !hard?.len) return null;
		}
		const d = dirs[j];
		const p = first(i, j, clearSet.first(), hard ? hard.first() : 1e400);
		if (p && w) p.score -= w * u * (d.x * out[i].x + d.y * out[i].y);
		return p;
	};
	const bounds = [[], []];
	const boundsOf = (i, w) => {
		const make = () => {
			return dirs.flatMap((_d, j) => {
				const p = first(i, j, baseFirst(i, j, 1), baseFirst(i, j, 0));
				if (p && w) p.score -= w * u * (dirs[j].x * out[i].x + dirs[j].y * out[i].y);
				return p ? [{
					j,
					p
				}] : [];
			}).sort((a, b) => better$1(a.p, b.p) || a.j - b.j);
		};
		return w ? make() : bounds[+mayCross][i] ??= make();
	};
	/** Label i's best free spot along its rays, `w` favouring rays away from the crowd. */
	const bestSpot = (i, w = 0) => {
		let best = null;
		let gathered = false;
		for (const { j, p: bound } of boundsOf(i, w)) {
			if (best && better$1(bound, best) >= 0) break;
			if (!gathered) gather(i), gathered = true;
			const p = spotOnRay(i, j, w);
			if (p && (!best || better$1(p, best) < 0)) best = p;
		}
		return best;
	};
	const cell = Math.max(u, Math.sqrt(frame.width * frame.height / Math.max(1, n)));
	const gx = Math.max(1, Math.ceil(frame.width / cell));
	const gy = Math.max(1, Math.ceil(frame.height / cell));
	const col = (x) => Math.max(0, Math.min(gx - 1, Math.floor((x - frame.left) / cell)));
	const row = (y) => Math.max(0, Math.min(gy - 1, Math.floor((y - frame.top) / cell)));
	const grid = Array.from({ length: gx * gy }, () => []);
	obs.forEach((b, k) => {
		for (let r = row(b.c.y - b.c.r); r <= row(b.c.y + b.c.r); r++) for (let q = col(b.c.x - b.c.r); q <= col(b.c.x + b.c.r); q++) grid[r * gx + q].push(k);
	});
	const seen = new Int32Array(obs.length);
	let stamp = 0;
	/** Calls fn for each obstacle whose bounding circle meets c, once each; stops when fn returns true. */
	const obsNear = (c, fn) => {
		stamp++;
		for (let r = row(c.y - c.r); r <= row(c.y + c.r); r++) for (let q = col(c.x - c.r); q <= col(c.x + c.r); q++) for (const k of grid[r * gx + q]) {
			if (seen[k] === stamp) continue;
			seen[k] = stamp;
			if (!apart(obs[k].c, c) && fn(obs[k])) return;
		}
	};
	/** Whether t lies in label i's static hard (kind 0) or clear (kind 1) set on ray j. */
	const inBase = (i, j, kind, t) => {
		const q = 2 * (i * R + j) + kind;
		for (let e = off[q]; e < off[q + 1]; e += 2) if (t >= baseIv[e] && t <= baseIv[e + 1]) return true;
		return false;
	};
	/** -1 when label i's spot leaves the frame or meets a hard obstacle; else how many soft ones its box covers. */
	const staticSoft = (i, p) => {
		if (p.ray >= 0 && inBase(i, p.ray, 1, p.t)) return 0;
		if (p.ray >= 0 && inBase(i, p.ray, 0, p.t)) return overSoft(i, p).soft;
		if (!contains(frame, p.box)) return -1;
		let soft = 0;
		obsNear(ringOf(p), (b) => {
			if (meetsBox(b.shape, p.box)) {
				if (b.hard) return (soft = -1) < 0;
				soft++;
			}
			if (p.leader && b.hard && !owns(i, b) && meetsSegment(b.shape, p.leader)) return (soft = -1) < 0;
		});
		return soft;
	};
	/** The spot with its count of soft obstacles. */
	const overSoft = (_i, p) => {
		let soft = 0;
		const b = p.box;
		obsNear({
			x: b.left + b.width / 2,
			y: b.top + b.height / 2,
			r: Math.hypot(b.width, b.height) / 2
		}, (o) => void (!o.hard && meetsBox(o.shape, b) && soft++));
		p.soft = soft;
		return p;
	};
	/** Whether a spot clashes with placed label k: boxes overlap, a leader crosses the other box, or leaders cross. */
	const clash = (a, k) => {
		const l = box[4 * k];
		const t = box[4 * k + 1];
		const w = box[4 * k + 2];
		const h = box[4 * k + 3];
		const b = a.box;
		if (Math.min(b.left + b.width, l + w) - Math.max(b.left, l) > 0 && Math.min(b.top + b.height, t + h) - Math.max(b.top, t) > 0) return true;
		const la = a.leader;
		if (la && segBox(la[0].x, la[0].y, la[1].x, la[1].y, l, t, w, h)) return true;
		if (!led[k]) return false;
		const lb = pos[k].leader;
		return segBox(lb[0].x, lb[0].y, lb[1].x, lb[1].y, b.left, b.top, b.width, b.height) || !!la && segmentsCross(la, lb);
	};
	/** The placed labels a spot of label i clashes with; null if it is not valid on its own or clashes with more than max. */
	const conflicts = (i, p, max) => {
		const soft = staticSoft(i, p);
		if (soft < 0) return null;
		if (soft && !mayCross) return null;
		p.soft = soft;
		const hit = [];
		const c = ringOf(p);
		const gathered = nearFor === i && p.ray >= 0;
		const far = p.t + reach[i] + m;
		for (let e = 0; e < (gathered ? byDist.length : n); e++) {
			const k = gathered ? byDist[e] : e;
			if (gathered && dist[k] > far) break;
			if (k === i || !pos[k] || gathered && !onRay(p.ray, k)) continue;
			const ex = c.x - ringX[k];
			const ey = c.y - ringY[k];
			const r = c.r + ringR[k];
			if (ex * ex + ey * ey > r * r || !clash(p, k)) continue;
			if (hit.push(k) > max) return null;
		}
		return gathered ? hit.sort((a, b) => a - b) : hit;
	};
	/**
	* Spots for label i that evict at most `max` placed labels, none locked by the current chain, cheapest first (fewest
	* evictions, then the least often evicted, then the shortest gap), one per set of evicted labels.
	*/
	const ejections = (i, locked, history, max, count) => {
		const boxFree = (j) => {
			const q = 2 * (i * R + j);
			hardSet.load(baseIv, off[q], off[q + 1]);
			for (const k of byDist) {
				if (dist[k] > hardSet.last() + reach[i] + m) break;
				if (onRay(j, k) && nearRayOf(i, j, k)) cutPlaced(i, j, k, hardSet, null, false);
			}
			return hardSet.first();
		};
		const found = [];
		let most = max;
		const tryAt = (j, t) => {
			const p = at(i, j, dirs[j], t);
			const hit = conflicts(i, p, most);
			if (!hit || hit.some(locked)) return;
			if (count === 1) most = hit.length;
			found.push({
				p,
				blockers: hit,
				cost: [
					hit.length,
					hit.reduce((s, k) => s + history[k], 0),
					p.soft,
					p.gap
				]
			});
		};
		const distinct = TUNE.distinct * u;
		gather(i);
		for (let j = 0; j < R; j += Math.max(1, Math.round(R / o.ejectRays))) {
			const q = 2 * (i * R + j);
			if (off[q + 1] === off[q]) continue;
			const free = boxFree(j);
			if (free < 1e400) tryAt(j, free);
			const t0 = baseIv[off[q]];
			if (Math.abs(t0 - free) > distinct) tryAt(j, t0);
			const t1 = t0 + TUNE.reach * u;
			if (t1 < baseIv[off[q] + 1] && Math.abs(t1 - free) > distinct) tryAt(j, t1);
		}
		const lex = (a, b) => a.reduce((r, x, k) => r || x - b[k], 0);
		const seen = /* @__PURE__ */ new Set();
		return found.sort((a, b) => lex(a.cost, b.cost)).filter((e) => {
			const key = [...e.blockers].sort((a, b) => a - b).join();
			return !seen.has(key) && !!seen.add(key);
		}).slice(0, count);
	};
	/** Domino ejection: each label left out takes a spot by evicting labels, which re-place the same way down a chain. */
	const eject = (passes, branch) => {
		const history = labels.map(() => 1);
		const lock = labels.map(() => 0);
		let chain = 0;
		for (let pass = 0; pass < passes; pass++) {
			let improved = false;
			const left = order(true).filter((i) => !pos[i]);
			if (!left.length) return;
			for (const i of left) {
				if (pos[i]) continue;
				const free = bestSpot(i);
				if (free) {
					put(i, free);
					improved = true;
					continue;
				}
				for (const root of ejections(i, () => false, history, CHAIN.wide, branch)) {
					const id = ++chain;
					const undo = [];
					const set = (k, p) => {
						undo.push([k, pos[k] ?? null]);
						if (p) put(k, p);
						else take(k);
						if (p) lock[k] = id;
					};
					const queue = [...root.blockers];
					for (const k of queue) set(k, null);
					set(i, root.p);
					let steps = 0;
					let ok = true;
					while (queue.length) {
						if (steps >= o.chainSteps || queue.length > o.queue) {
							ok = false;
							break;
						}
						const v = queue.shift();
						if (pos[v]) continue;
						const spot = bestSpot(v);
						if (spot) {
							set(v, spot);
							continue;
						}
						steps++;
						const max = !queue.length && steps <= CHAIN.wideSteps ? CHAIN.wide : 1;
						const next = ejections(v, (k) => lock[k] === id, history, max, 1)[0];
						if (!next) {
							ok = false;
							break;
						}
						for (const k of next.blockers) {
							set(k, null);
							queue.push(k);
							history[k] += CHAIN.history;
						}
						set(v, next.p);
					}
					if (ok) {
						improved = true;
						break;
					}
					for (const [k, p] of undo.reverse()) if (p) put(k, p);
					else take(k);
				}
			}
			if (!improved) return;
		}
	};
	/** Whether p brings label i closer than q without covering more soft obstacles. */
	const closer = (p, q, by = m) => p.soft <= q.soft && p.gap < q.gap - by;
	const settle = TUNE.settle * u;
	/** Leader compaction: pull each label in to its best free spot, or swap it with the one label in its way. */
	const compact = () => {
		const history = labels.map(() => 1);
		for (let pass = 0; pass < o.compaction; pass++) {
			let improved = false;
			const far = labels.map((_l, i) => i).filter((i) => pos[i] && pos[i].gap > m).sort((a, b) => pos[b].gap - pos[a].gap || a - b);
			for (const i of far) {
				const old = pos[i];
				take(i);
				const p = bestSpot(i);
				if (p && closer(p, old)) improved = true;
				put(i, p && closer(p, old) ? p : old);
			}
			for (const i of far.slice(0, o.swaps)) {
				const old = pos[i];
				if (old.gap < settle) continue;
				take(i);
				let swapped = false;
				for (const c of ejections(i, () => false, history, 1, o.swapTries)) {
					if (c.blockers.length !== 1 || !closer(c.p, old, settle)) continue;
					const b = c.blockers[0];
					const oldB = pos[b];
					take(b);
					put(i, c.p);
					const nb = bestSpot(b);
					if (nb && nb.soft <= oldB.soft && c.p.gap + nb.gap < old.gap + oldB.gap - settle) {
						put(b, nb);
						swapped = improved = true;
						break;
					}
					take(i);
					put(b, oldB);
				}
				if (!swapped) put(i, old);
			}
			if (!improved) break;
		}
		for (let i = 0; i < n; i++) {
			const old = pos[i];
			if (!old || old.gap < settle) continue;
			take(i);
			let best = old;
			const a0 = Math.atan2(old.d.y, old.d.x);
			for (let k = -o.turns; k <= o.turns; k++) {
				const a = a0 + k * step / (o.turns + 1);
				const d = {
					x: Math.cos(a),
					y: Math.sin(a)
				};
				const ok = (t) => {
					const p = at(i, -1, d, t);
					const hit = conflicts(i, p, 0);
					if (hit && !hit.length && (p.soft - best.soft || p.gap - best.gap) < 0) best = p;
					return !!hit && !hit.length;
				};
				let [lo, hi] = [Math.min(hw[i], hh[i]) + labels[i].at.r, old.t];
				if (!ok(hi)) continue;
				for (let s = 0; s < o.halvings; s++) {
					const mid = (lo + hi) / 2;
					if (ok(mid)) hi = mid;
					else lo = mid;
				}
			}
			put(i, best);
		}
	};
	for (const i of order(false)) {
		const p = bestSpot(i, TUNE.outward);
		if (p) put(i, p);
	}
	if (placedCount() < n) eject(o.passes, o.branch);
	mayCross = true;
	if (placedCount() < n && obs.some((b) => !b.hard)) eject(o.passes, o.branch);
	compact();
	return pos.map((p, i) => p && {
		box: p.box,
		...p.leader ? { leader: p.leader } : {},
		soft: staticSoft(i, p) > 0
	});
}
// src/core/chart/labels.ts
var obstaclesOf = (marks) => flatten(marks).flatMap((m) => {
	const o = obstacleOf(m);
	const size = m.kind === "text" ? m.style.size : void 0;
	return o === "none" ? [] : shapesOf(m).map((shape) => ({
		shape,
		hard: o === "hard",
		key: m.key,
		size
	}));
});
/** The point solver casts rays: a filled polygon reaches it as its edges. */
var blockersOf = (marks, text) => obstaclesOf(marks).flatMap(({ shape: s, size, ...o }) => {
	if (s.kind === "rect" && size !== void 0 && text) return [{
		shape: {
			kind: "rect",
			rect: text(s.rect, size)
		},
		...o
	}];
	if (s.kind !== "polygon") return [{
		shape: s,
		...o
	}];
	return s.points.map((p, i) => ({
		shape: {
			kind: "segment",
			seg: [p, s.points[(i + 1) % s.points.length]]
		},
		...o
	}));
});
/**
* Fewer soft crossings first, then fewer through the text, then lower cost: a label or its leader crosses a line only
* when no clear spot is left, and a leader takes the crossing rather than the text.
*/
var better = (a, b) => a.soft - b.soft || a.onText - b.onText || a.cost - b.cost;
/** Whether two placed candidates may not both stand. */
function clash(a, b) {
	if (textsMeet(a.box, a.text.size, b.box, b.text.size)) return true;
	if (a.leader && (segmentMeetsRect(a.leader, b.box) || b.leader && segmentsCross(a.leader, b.leader))) return true;
	return !!b.leader && segmentMeetsRect(b.leader, a.box);
}
/**
* Places labels inside `bounds` so none overlaps another, none covers a hard mark that is not its own, and leaders
* cross neither labels, hard foreign marks nor each other. A label or its leader covers soft marks (lines) only when
* it has no clear spot.
* Returns what it placed and what it dropped, with the reason.
*/
function place(specs, marks, bounds, fontSize, pointOptions = {}) {
	const first = placeCandidates(specs, marks, bounds);
	const kept = first.placed.filter((q) => !q.spec.point || !q.soft);
	const rest = specs.filter((s) => s.point && !s.fixed && !kept.some((q) => q.spec === s)).map((s) => {
		const size = first.sizes.get(s.role ?? "label");
		const text = s.candidates.map((c) => c.text).find((t) => t.size === size && t.lines.length === 1);
		return text ? {
			...s,
			point: {
				...s.point,
				text
			}
		} : s;
	});
	return rest.length ? placeAround(rest, {
		...first,
		placed: kept
	}, marks, bounds, fontSize, pointOptions) : first;
}
function placeCandidates(specs, marks, bounds) {
	const obstacles = obstaclesOf(marks);
	const fixed = specs.filter((s) => s.fixed);
	const free = specs.filter((s) => !s.fixed).sort((a, b) => a.id < b.id ? -1 : a.id > b.id ? 1 : 0);
	const valid = /* @__PURE__ */ new Map();
	for (const s of free) {
		const ok = s.candidates.flatMap((c) => {
			if (!contains(bounds, c.box)) return [];
			let soft = 0;
			let onText = 0;
			for (const o of obstacles) {
				const own = o.key !== void 0 && o.key === s.key;
				if (c.leader && !own && shapeMeetsSegment(o.shape, c.leader)) {
					if (o.hard) return [];
					soft++;
				}
				if (!(o.size !== void 0 && o.shape.kind === "rect" ? textsMeet(o.shape.rect, o.size, c.box, c.text.size) : shapeMeetsRect(o.shape, c.box, 1e-9))) continue;
				if (o.hard && !(own && c.onOwn) && !(c.on !== void 0 && o.key === c.on)) return [];
				if (!o.hard) soft++, onText++;
			}
			return [{
				...c,
				soft,
				onText
			}];
		});
		valid.set(s, ok.sort(better));
	}
	const roleOf = (s) => s.role ?? "label";
	const roles = [...new Set(free.map(roleOf))];
	const sizesOf = (r) => free.filter((s) => roleOf(s) === r).flatMap((s) => s.candidates.map((c) => c.text.size));
	const ladder = new Map(roles.map((r) => [r, [...new Set(sizesOf(r))].sort((x, y) => y - x)]));
	const step = new Map(roles.map((r) => [r, 0]));
	const atStep = (s) => {
		const [want, below = 0] = ladder.get(roleOf(s)).slice(step.get(roleOf(s)));
		return valid.get(s).filter((c) => c.text.size <= want + 1e-9 && c.text.size > below + 1e-9);
	};
	const solveAt = () => solve$1(free, fixed, new Map(free.map((s) => [s, atStep(s)])));
	let best = solveAt();
	for (;;) {
		const short = roles.filter((r) => step.get(r) + 1 < ladder.get(r).length && best.failed.some((s) => roleOf(s) === r && valid.get(s).length));
		if (!short.length) break;
		const groups = short.length > 1 ? [...short.map((r) => [r]), short] : [short];
		let top;
		for (let d = 1; d < Math.max(...short.map((r) => ladder.get(r).length)); d++) for (const rs of groups) {
			const moves = rs.filter((r) => step.get(r) + d < ladder.get(r).length).map((r) => [r, step.get(r) + d]);
			if (!moves.length) continue;
			const was = new Map(step);
			for (const [r, k] of moves) step.set(r, k);
			const p = solveAt();
			for (const [r, k] of was) step.set(r, k);
			if (p.failed.length < (top?.p ?? best).failed.length) top = {
				moves,
				p
			};
		}
		if (!top) break;
		for (const [r, k] of top.moves) step.set(r, k);
		best = top.p;
	}
	const { at, failed } = best;
	return {
		sizes: new Map(roles.map((r) => [r, ladder.get(r)[step.get(r)]])),
		placed: [...fixed.map((spec) => ({
			spec,
			at: spec.fixed
		})), ...free.flatMap((spec) => at.has(spec) ? [{
			spec,
			at: at.get(spec),
			soft: at.get(spec).soft > 0
		}] : [])],
		dropped: failed.filter((s) => !s.point).map((s) => ({
			text: s.text,
			box: s.home ?? s.candidates[0]?.box ?? rectAt(bounds.left, bounds.top, 0, 0),
			reason: valid.get(s).length ? "crowded out by other labels" : "no spot clear of marks and frame"
		}))
	};
}
/** Places the free labels, each on one of its `valid` candidates, around the fixed ones. */
function solve$1(free, fixed, valid) {
	const group = new Map(free.map((s) => [s, -(s.priority ?? 0)]));
	const run = () => {
		const live = new Map([...valid].map(([s, cs]) => [s, cs.filter((c) => !fixed.some((f) => clash(f.fixed, c)))]));
		const placed = [];
		const failed = [];
		while (live.size) {
			let pick = null;
			for (const s of live.keys()) {
				if (!pick) pick = s;
				const [gs, gp] = [group.get(s), group.get(pick)];
				if (gs < gp || gs === gp && live.get(s).length < live.get(pick).length) pick = s;
			}
			const cs = live.get(pick);
			live.delete(pick);
			if (!cs.length) {
				failed.push(pick);
				continue;
			}
			const at = cs[0];
			placed.push({
				spec: pick,
				at
			});
			for (const [s, others] of live) live.set(s, others.filter((c) => !clash(at, c)));
		}
		const total = (k) => placed.reduce((sum, p) => sum + p.at[k], 0);
		return {
			placed,
			failed,
			soft: total("soft"),
			onText: total("onText"),
			cost: total("cost")
		};
	};
	let best = run();
	const promoted = /* @__PURE__ */ new Set();
	for (let last = best; last.failed.some((s) => !promoted.has(s) && valid.get(s).length);) {
		for (const s of last.failed) {
			if (promoted.has(s)) continue;
			promoted.add(s);
			group.set(s, group.get(s) - 1);
		}
		last = run();
		if (last.failed.length < best.failed.length || last.failed.length === best.failed.length && better(last, best) < 0) best = last;
	}
	const at = new Map(best.placed.map((p) => [p.spec, p.at]));
	const freeSpot = (s) => valid.get(s).find((c) => !fixed.some((f) => clash(f.fixed, c)) && ![...at].some(([o, oc]) => o !== s && clash(oc, c)));
	for (let changed = true; changed;) {
		changed = false;
		for (const s of free) {
			const c = freeSpot(s);
			const now = at.get(s);
			if (c && (!now || better(c, now) < -1e-9)) {
				at.set(s, c);
				changed = true;
			}
		}
	}
	return {
		at,
		failed: free.filter((s) => !at.has(s))
	};
}
/**
* No ejection: for the tries that only pick a font size and wraps. A greedy solve is about a tenth of a full one on a
* crowded scatter, and the ladder may run a dozen tries.
*/
var SCOUT = {
	passes: 0,
	compaction: 0,
	swaps: 0
};
/**
* Places the labels `build` makes at a font size, each in its number of lines: the labels dropped or over a soft mark
* wrap to `MAX_LABEL_LINES` once; while any still is, all shrink together down `SHRINK`, not under `MIN_FONT`. The tries
* run the point solver without ejection; the one that drops fewest, then covers fewest soft marks, is placed again
* in full unless it was already clean.
*/
function placeFitting(build, marks, bounds, fontSize) {
	const wrapped = /* @__PURE__ */ new Set();
	const score = (p) => [p.dropped.length, p.placed.filter((q) => q.soft).length];
	const worse = (p, q) => (score(p)[0] - score(q)[0] || score(p)[1] - score(q)[1]) > 0;
	let best;
	for (const k of SHRINK.filter((k, n) => !n || fontSize * k >= 6)) {
		for (let round = 0, more = true; more && round < 2; round++) {
			const lines = (id) => wrapped.has(id) ? 2 : 1;
			const specs = build(fontSize * k, lines);
			const p = place(specs, marks, bounds, fontSize * k, SCOUT);
			if (!best || worse(best.p, p)) best = {
				p,
				size: fontSize * k,
				wrapped: new Set(wrapped)
			};
			const clear = new Set(p.placed.filter((q) => !q.soft).map((q) => q.spec.id));
			more = false;
			for (const s of specs) if (!clear.has(s.id) && !wrapped.has(s.id)) more = !!wrapped.add(s.id);
		}
		if (!score(best.p).some(Boolean)) return best.p;
	}
	const { size, wrapped: w } = best;
	const full = place(build(size, (id) => w.has(id) ? 2 : 1), marks, bounds, size);
	return worse(full, best.p) ? best.p : full;
}
/** The part of `a` inside `b` (empty when they do not meet). */
function cut(a, b) {
	const [l, t] = [Math.max(a.left, b.left), Math.max(a.top, b.top)];
	return rectAt(l, t, Math.max(0, Math.min(right(a), right(b)) - l), Math.max(0, Math.min(bottom(a), bottom(b)) - t));
}
/** Point labels through the solver, clear of the marks and of the labels placed before them. */
function placeAround(specs, before, marks, bounds, fontSize, options) {
	const own = clearance(fontSize);
	const asText = (r, size) => {
		const c = clearance((size + fontSize) / 2);
		const [dx, dy] = [c.x - own.x, c.y - own.y];
		return rectAt(r.left - dx, r.top - dy, r.width + 2 * dx, r.height + 2 * dy);
	};
	const obstacles = [...blockersOf(marks, asText), ...before.placed.flatMap(({ at }) => [{
		shape: {
			kind: "rect",
			rect: asText(at.box, at.text.size)
		},
		hard: true
	}, ...at.leader ? [{
		shape: {
			kind: "segment",
			seg: at.leader
		},
		hard: true
	}] : []])];
	const out = placePoints(specs.map((s) => ({
		at: s.point.at,
		width: s.point.text.width,
		height: s.point.text.height,
		key: s.key
	})), obstacles, specs.reduce((f, s) => s.point.within ? cut(f, s.point.within) : f, bounds), {
		pad: clearance(fontSize),
		leaderAfter: em(fontSize, SPACE.near),
		...options
	});
	return {
		placed: [...before.placed, ...specs.flatMap((spec, i) => {
			const p = out[i];
			return p ? [{
				spec,
				soft: p.soft,
				at: {
					box: p.box,
					text: spec.point.text,
					align: "center",
					cost: 0,
					...p.leader ? { leader: p.leader } : {}
				}
			}] : [];
		})],
		dropped: [...before.dropped, ...specs.flatMap((s, i) => out[i] ? [] : [{
			text: s.text,
			box: s.home ?? rectAt(s.point.at.x, s.point.at.y, s.point.text.width, s.point.text.height),
			reason: "crowded out by other labels"
		}])]
	};
}
/** The marks with every breaking line cut where placed labels cross it, a clearance either side. */
function breakUnder(marks, p) {
	const boxes = p.placed.map(({ at }) => {
		const c = clearance(at.text.size);
		return rectAt(at.box.left - c.x, at.box.top - c.y, at.box.width + 2 * c.x, at.box.height + 2 * c.y);
	});
	return marks.flatMap((m) => m.kind === "line" && m.breaks ? cutLine(m, boxes) : [m]);
}
/** The scene marks of placed labels: their text and leaders. */
function labelMarks(p) {
	return p.placed.flatMap(({ spec, at }) => {
		const b = at.box;
		const turned = !!at.rotation && at.rotation % 180 !== 0;
		const text = {
			kind: "text",
			role: spec.role ?? "label",
			key: spec.key,
			box: turned ? {
				left: b.left + (b.width - b.height) / 2,
				top: b.top + (b.height - b.width) / 2,
				width: b.height,
				height: b.width
			} : b,
			...at.rotation ? { rotation: at.rotation } : {},
			...at.on !== void 0 ? { on: at.on } : {},
			lines: at.text.lines,
			style: {
				size: at.text.size,
				color: at.color ?? spec.color,
				bold: spec.bold,
				align: at.align
			}
		};
		if (!at.leader) return [text];
		return [{
			kind: "line",
			role: "leader",
			name: "cc-leader",
			key: spec.key,
			seg: at.leader,
			stroke: {
				color: COLORS.ink,
				weight: STROKE.leader
			}
		}, text];
	});
}
/** Directions in preference order: below, above, right, left, then the corners. */
var PREFERRED = [
	{
		x: 0,
		y: 1
	},
	{
		x: 0,
		y: -1
	},
	{
		x: 1,
		y: 0
	},
	{
		x: -1,
		y: 0
	},
	{
		x: Math.SQRT1_2,
		y: -Math.SQRT1_2
	},
	{
		x: -Math.SQRT1_2,
		y: -Math.SQRT1_2
	},
	{
		x: Math.SQRT1_2,
		y: Math.SQRT1_2
	},
	{
		x: -Math.SQRT1_2,
		y: Math.SQRT1_2
	}
];
/** Directions between the preferred ones, tried after them at each distance. */
var BETWEEN = PREFERRED.map((_d, i) => {
	const a = Math.PI / 8 + i * Math.PI / 4;
	return {
		x: Math.cos(a),
		y: Math.sin(a)
	};
});
var alignFor = (d) => Math.abs(d.x) < 1e-6 ? "center" : d.x > 0 ? "left" : "right";
/** The box of size w x h whose edge point facing back along `d` sits at `p`. */
function boxFrom(p, d, w, h) {
	const m = Math.max(Math.abs(d.x), Math.abs(d.y));
	return rectAt(p.x + (d.x / m - 1) * (w / 2), p.y + (d.y / m - 1) * (h / 2), w, h);
}
/** The leader from a disc's rim to the nearest point of a box. */
function leaderTo(d, box) {
	const to = nearestIn(box, d);
	const len = Math.hypot(to.x - d.x, to.y - d.y);
	if (len <= d.r) return void 0;
	return [{
		x: d.x + (to.x - d.x) * d.r / len,
		y: d.y + (to.y - d.y) * d.r / len
	}, to];
}
/** The box w x h out from a disc along unit direction `d`, as near as it goes with its nearest point `gap` off the rim. */
function touching(disc, d, w, h, gap) {
	const o = boxFrom({
		x: 0,
		y: 0
	}, d, w, h);
	const reach = disc.r + gap;
	const [ax, ay] = [d.x >= 0 ? o.left : -right(o), d.y >= 0 ? o.top : -bottom(o)];
	const [ux, uy] = [Math.abs(d.x), Math.abs(d.y)];
	let t = Math.min(ux > 1e-9 ? (reach - ax) / ux : 1e400, uy > 1e-9 ? (reach - ay) / uy : 1e400);
	const b = ax * ux + ay * uy;
	const q = b * b - (ax * ax + ay * ay - reach * reach);
	if (q >= 0) {
		const tq = -b + Math.sqrt(q);
		if (tq < t && ax + ux * tq > 0 && ay + uy * tq > 0) t = tq;
	}
	t = Math.max(0, t);
	return rectAt(disc.x + o.left + d.x * t, disc.y + o.top + d.y * t, w, h);
}
/**
* Candidates around a disc (a point when r is 0), for each shape: the box touches the disc a pad away in each
* direction, then steps outward until it leaves `bounds` or its leader would be longer than `reach`. Past `SPACE.near`
* a label hangs on a leader.
* `dirs` defaults to that order; a pie passes its slice's angle. `from` is the point the label belongs to
* when it is not the disc's centre (a slice's rim point): nearness, cost and the leader are measured from it.
*/
function around(anchor, shapes, bounds, fontSize, dirs = PREFERRED, from, reach = 1e400) {
	const out = [];
	const extra = dirs === PREFERRED ? BETWEEN : [];
	const pad = em(fontSize, SPACE.pad);
	const step = em(fontSize, SPACE.gap);
	const near = em(fontSize, SPACE.near);
	for (const shape of shapes) for (let gap = pad; gap <= reach + pad; gap += step) {
		let any = false;
		[...dirs, ...extra].forEach((d, rank) => {
			const box = touching(anchor, d, shape.width, shape.height, gap);
			if (!rectsMeet(box, bounds)) return;
			any = true;
			const to = from && nearestIn(box, from);
			const dist = from ? Math.hypot(to.x - from.x, to.y - from.y) : gap;
			const leader = dist <= near ? void 0 : from ? [from, to] : leaderTo(anchor, box);
			if (leader && Math.hypot(leader[1].x - leader[0].x, leader[1].y - leader[0].y) > reach) return;
			out.push({
				box,
				text: shape,
				align: alignFor(d),
				leader,
				cost: dist + em(fontSize, LABEL_COST.rank * Math.min(rank, dirs.length) + LABEL_COST.shape * shape.rank) + (leader ? em(fontSize, LABEL_COST.leader) : 0)
			});
		});
		if (!any) break;
	}
	return out;
}
/** The candidate centred on a point, for a label that sits on its own mark. */
var centred = (c, text, cost = 0) => ({
	box: rectAt(c.x - text.width / 2, c.y - text.height / 2, text.width, text.height),
	text,
	align: "center",
	cost,
	onOwn: true
});
/**
* Candidates for a rect's label (a bar segment's value): centred inside at each shape that fits, drawn in `inside`
* colour, then beside the rect on `sides` in order of preference.
*/
function inOrBeside(r, shapes, fontSize, sides = [], inside) {
	if (Math.min(r.width, r.height) < STROKE.axis) return [];
	const pad = em(fontSize, SPACE.pad);
	const cost = (m, rank) => em(fontSize, LABEL_COST.rank * rank + LABEL_COST.shape * m.rank);
	return [...shapes.filter((m) => m.width + 2 * pad <= r.width && m.height <= r.height).flatMap((m) => {
		const c = {
			...centred(centre(r), m, cost(m, 0)),
			color: inside
		};
		const [sx, sy] = [(r.width - 2 * pad - m.width) / 2, (r.height - 2 * pad - m.height) / 2];
		return [c, ...[[sx, 0], [0, sy]].filter(([dx, dy]) => dx + dy > 0).flatMap(([dx, dy]) => [...sliding(c, -dx, -dy, pad).slice(1), ...sliding(c, dx, dy, pad).slice(1)])];
	}), ...besides(r, shapes, fontSize, sides, 1)];
}
/**
* Candidates beside a rect on `sides` in order of preference. Beside a short rect a centred box overhangs both its
* ends: it may also be flush with either end, still level with the rect (a box wholly past an end reads as the next
* mark's label).
*/
function besides(r, shapes, fontSize, sides, rank0 = 0) {
	return shapes.flatMap((m) => sides.flatMap((side, i) => {
		const c = beside(r, m, side, fontSize, em(fontSize, LABEL_COST.rank * (i + rank0) + LABEL_COST.shape * m.rank));
		const flat = side === "above" || side === "below";
		const slack = flat ? (m.width - r.width) / 2 : (m.height - r.height) / 2;
		if (slack <= 0) return [c];
		return [c, ...[-1, 1].map((d) => (flat ? sliding(c, d * slack, 0, slack) : sliding(c, 0, d * slack, slack))[1])];
	}));
}
/** Candidates that slide a box from `from` toward `to` in steps of `step`, each step costing its length. */
function sliding(from, dx, dy, step) {
	const len = Math.hypot(dx, dy);
	const n = step > 0 ? Math.floor(len / step) : 0;
	return Array.from({ length: n + 1 }, (_x, i) => ({
		...from,
		box: {
			...from.box,
			left: from.box.left + dx * i / Math.max(1, n),
			top: from.box.top + dy * i / Math.max(1, n)
		},
		cost: from.cost + len * i / Math.max(1, n)
	}));
}
/** A box's spot beside a rect: above, below, left or right of it, a pad away (labels over bars). */
function beside(r, text, side, fontSize, cost = 0) {
	const pad = em(fontSize, SPACE.pad);
	const cx = r.left + r.width / 2 - text.width / 2;
	const cy = r.top + r.height / 2 - text.height / 2;
	const [left, top, align] = side === "above" ? [
		cx,
		r.top - pad - text.height,
		"center"
	] : side === "below" ? [
		cx,
		bottom(r) + pad,
		"center"
	] : side === "left" ? [
		r.left - pad - text.width,
		cy,
		"right"
	] : [
		right(r) + pad,
		cy,
		"left"
	];
	return {
		box: rectAt(left, top, text.width, text.height),
		text,
		align,
		cost
	};
}
/**
* The 1-D spreader: moves items (centre `y`, extent `h`) apart so none overlaps, in order, each as near its wish as
* the others allow (least squares, by pooling adjacent violators), within [lo, hi] when they fit. Items keep `gap`
* apart, narrowed towards `least` when that is what fits them in [lo, hi].
*/
function spread(items, gap, lo = -1e400, hi = 1e400, least = gap) {
	items.sort((p, q) => p.y - q.y);
	const free = hi - lo - items.reduce((s, it) => s + it.h, 0);
	if (items.length > 1 && Number.isFinite(free)) gap = Math.max(least, Math.min(gap, free / (items.length - 1)));
	const off = [];
	items.forEach((it, i) => off.push(i ? off[i - 1] + items[i - 1].h / 2 + gap + it.h / 2 : 0));
	const blocks = [];
	for (const [i, it] of items.entries()) {
		blocks.push({
			sum: it.y - off[i],
			n: 1
		});
		while (blocks.length > 1) {
			const b = blocks[blocks.length - 1];
			const a = blocks[blocks.length - 2];
			if (a.sum / a.n <= b.sum / b.n) break;
			blocks.splice(-2, 2, {
				sum: a.sum + b.sum,
				n: a.n + b.n
			});
		}
	}
	if (!items.length) return;
	const first = lo + items[0].h / 2;
	const last = hi - items.at(-1).h / 2 - off.at(-1);
	let i = 0;
	for (const b of blocks) for (let k = 0; k < b.n; k++, i++) {
		const base = Math.max(first, Math.min(b.sum / b.n, Math.max(first, last)));
		items[i].y = base + off[i];
	}
}
// src/core/chart/guides.ts
var AXIS_STROKE = {
	color: COLORS.ink,
	weight: STROKE.axis
};
/** A text mark for measured text, its box anchored at `at` by fractions of its size (0.5, 0.5 centres it). */
function textMark(m, at, ax, ay, style, role, key) {
	return {
		kind: "text",
		role,
		key,
		box: rectAt(at.x - m.width * ax, at.y - m.height * ay, m.width, m.height),
		lines: m.lines,
		...m.runs && { runs: m.runs },
		style: {
			...style,
			size: m.size
		}
	};
}
var line$1 = (a, b, role, stroke = AXIS_STROKE, key) => ({
	kind: "line",
	role,
	key,
	seg: [a, b],
	stroke
});
/** A value axis: outside ticks and tick labels, every k-th label kept when they would collide. */
function axis(spec) {
	const { side, fontSize: fs } = spec;
	const vertical = side === "left" || side === "right";
	const style = { size: fs };
	const labels = (plot) => {
		const s = spec.scaleFor(plot);
		const items = s.ticks.map((v) => ({
			v,
			pos: s.map(v),
			m: measure(spec.format(v, s), style)
		}));
		const extent = (i) => vertical ? items[i].m.height : items[i].m.width;
		const space = em(fs, vertical ? 0 : SPACE.tickSpace);
		let every = 1;
		for (let i = 1; i < items.length; i++) {
			const pitch = Math.abs(items[i].pos - items[i - 1].pos);
			every = Math.max(every, Math.ceil(((extent(i) + extent(i - 1)) / 2 + space) / Math.max(1e-9, pitch)));
		}
		return {
			s,
			items: items.map((it, i) => ({
				...it,
				shown: i % every === 0
			}))
		};
	};
	const reach = SPACE.tick + em(fs, SPACE.pad);
	const guide = {
		side,
		size: (plot) => {
			const { items } = labels(plot);
			const ms = items.filter((x) => x.shown).map((x) => x.m);
			return reach + Math.max(0, ...ms.map((m) => vertical ? m.width : m.height));
		},
		overhang: (plot) => {
			const { items } = labels(plot);
			const [lo, hi] = vertical ? [plot.top, plot.top + plot.height] : [plot.left, plot.left + plot.width];
			let a = 0;
			let b = 0;
			for (const it of items.filter((x) => x.shown)) {
				const half = (vertical ? it.m.height : it.m.width) / 2;
				a = Math.max(a, lo - (it.pos - half));
				b = Math.max(b, it.pos + half - hi);
			}
			return [a, b];
		}
	};
	/** The axis's marks; a tick label that would come too near a box in `avoid` (another axis's labels) is left out. */
	const marks = (plot, avoid = []) => {
		const { s, items } = labels(plot);
		const edge = {
			left: plot.left,
			right: plot.left + plot.width,
			top: plot.top,
			bottom: plot.top + plot.height
		}[side];
		const base = spec.at?.(plot, s) ?? edge;
		const out = side === "left" || side === "top" ? -1 : 1;
		const ax = side === "left" ? 1 : side === "right" ? 0 : .5;
		const ay = side === "top" ? 1 : side === "bottom" ? 0 : .5;
		const align = side === "left" ? "right" : side === "right" ? "left" : "center";
		return items.flatMap(({ v, pos, m, shown }) => {
			const p = (d) => vertical ? {
				x: edge + out * d,
				y: pos
			} : {
				x: pos,
				y: base + out * d
			};
			const tick = spec.ticks === false ? [] : [{
				...line$1(vertical ? {
					x: edge,
					y: pos
				} : {
					x: pos,
					y: base
				}, p(SPACE.tick), "tick"),
				name: "cc-tick"
			}];
			const label = textMark(m, p(reach), ax, ay, {
				color: COLORS.ink,
				align
			}, "tick-label", String(v));
			return shown && !avoid.some((r) => textsMeet(r, fs, label.box, fs)) ? [...tick, label] : tick;
		});
	};
	return {
		guide,
		marks,
		labels
	};
}
/**
* Labels along a category side (names under columns, totals over them, row names beside bars): one per category,
* centred in its slot. All take the largest shrink step at which every label fits its slot; failing that, labels
* alternate between two rows; failing that, the largest step at which every label that fits its slot at all does, and
* one that never fits stands in a second row at that step. When none fits, every k-th label at the smallest step. `specs` go into the chart's one
* placement call.
*/
function categoryAxis(spec) {
	const { side, fontSize: fs, role } = spec;
	const vertical = side === "left" || side === "right";
	const out = side === "left" || side === "top" ? -1 : 1;
	const wide = spec.maxWidth ?? 1e400;
	const gapAt = (plot) => typeof spec.gap === "function" ? spec.gap(plot) : spec.gap ?? em(fs, SPACE.pad);
	const measureIn = (i, size, room) => {
		const c = clearance(size);
		const m = measure(spec.texts[i], {
			size,
			bold: spec.bold
		}, vertical ? wide : room - c.x);
		return (vertical ? m.height + c.y : m.width + c.x) <= room && m.width <= wide && m.lines.length <= 2 ? m : null;
	};
	/**
	* The labels drawn, their shapes and rows. A label too wide for its slot at every step stands in a second row on
	* one line, where it may reach over its neighbours' slots if the placer finds it clear.
	*/
	const shown = (plot) => {
		const slots = spec.slots(plot);
		const idx = slots.flatMap((_s, i) => spec.texts[i] == null ? [] : [i]);
		const sizes = sizesFor(fs);
		const least = sizes.at(-1);
		const fitting = idx.filter((i) => measureIn(i, least, slots[i][1] - slots[i][0]));
		if (!vertical && idx.length > 1 && fitting.length < idx.length) {
			const mid = slots.map(([p, q]) => (p + q) / 2);
			const room = (j) => {
				const i = idx[j];
				const [p, q] = [idx[j - 1], idx[j + 1]].map((h, k) => h === void 0 ? slots[i][k] : mid[h]);
				return q - p;
			};
			const size = sizes.find((z) => idx.every((i, j) => measureIn(i, z, room(j))));
			if (size !== void 0) return new Map(idx.map((i, j) => [i, {
				m: measureIn(i, size, room(j)),
				row: j % 2
			}]));
		}
		if (fitting.length) {
			const size = sizes.find((z) => fitting.every((i) => measureIn(i, z, slots[i][1] - slots[i][0]))) ?? least;
			return new Map(idx.map((i) => {
				const m = fitting.includes(i) ? measureIn(i, size, slots[i][1] - slots[i][0]) : null;
				if (m) return [i, {
					m,
					row: 0
				}];
				return [i, vertical ? null : {
					m: measure(spec.texts[i], {
						size,
						bold: spec.bold
					}),
					row: 1
				}];
			}));
		}
		const mid = slots.map(([p, q]) => (p + q) / 2);
		for (let k = 2; k <= idx.length; k++) {
			const pick = idx.filter((_i, j) => j % k === 0);
			const ms = pick.map((i, j) => {
				const near = [pick[j - 1], pick[j + 1]].flatMap((h) => h === void 0 ? [] : [Math.abs(mid[h] - mid[i])]);
				return measureIn(i, least, near.length ? Math.min(...near) : vertical ? plot.height : plot.width);
			});
			if (ms.every(Boolean)) return new Map(pick.map((i, j) => [i, {
				m: ms[j],
				row: 0
			}]));
		}
		return new Map(idx.map((i) => [i, null]));
	};
	const specs = (plot) => {
		const slots = spec.slots(plot);
		const ends = spec.ends?.(plot);
		const gap = gapAt(plot);
		const ms = shown(plot);
		const column = Math.max(0, ...[...ms.values()].map((e) => e?.m.width ?? 0));
		const rowPitch = Math.max(0, ...[...ms.values()].map((e) => e?.row ? 0 : (e?.m.height ?? 0) + clearance(e?.m.size ?? 0).y));
		const edgeOf = {
			left: plot.left,
			right: right(plot),
			top: plot.top,
			bottom: bottom(plot)
		}[side];
		return [...ms].map(([i, e]) => {
			const m = e?.m ?? measure(spec.texts[i], {
				size: sizesFor(fs).at(-1),
				bold: spec.bold
			});
			const mid = (slots[i][0] + slots[i][1]) / 2;
			const edge = (ends?.[i] ?? edgeOf) + out * (gap + (e?.row ? rowPitch : 0));
			let box;
			let align = "center";
			if (vertical) {
				const far = spec.align === "far";
				const left = side === "left" ? far ? edge - column : edge - m.width : far ? edge + column - m.width : edge;
				align = side === "left" !== far ? "right" : "left";
				box = rectAt(left, mid - m.height / 2, m.width, m.height);
			} else box = rectAt(mid - m.width / 2, out > 0 ? edge : edge - m.height, m.width, m.height);
			const candidates = e ? [{
				box,
				text: m,
				align,
				cost: 0
			}] : [];
			return {
				id: `${role}:${String(i).padStart(4, "0")}`,
				text: spec.texts[i],
				key: spec.keys?.[i],
				role,
				color: COLORS.ink,
				bold: spec.bold,
				priority: 1,
				candidates,
				home: box
			};
		});
	};
	const boxes = (plot) => specs(plot).flatMap((s) => s.candidates.map((c) => c.box));
	return {
		guide: {
			side,
			size: (plot) => {
				const reach = boxes(plot).map((b) => side === "left" ? plot.left - b.left : side === "right" ? right(b) - right(plot) : side === "top" ? plot.top - b.top : bottom(b) - bottom(plot));
				return Math.max(0, ...reach);
			},
			overhang: (plot) => {
				const bs = boxes(plot);
				return vertical ? [Math.max(0, ...bs.map((b) => plot.top - b.top)), Math.max(0, ...bs.map((b) => bottom(b) - bottom(plot)))] : [Math.max(0, ...bs.map((b) => plot.left - b.left)), Math.max(0, ...bs.map((b) => right(b) - right(plot)))];
			}
		},
		specs
	};
}
/**
* Text set in a box (a table cell, a chevron, an agenda row): wrapped to the box's width, shrunk down the ladder until
* it fits, anchored at fractions (ax, ay) of the box. Dropped, with the reason, when no size fits.
*/
function boxText(text, style, box, ax, ay, role, key) {
	const m = fit$1(text, style, box.width, 1e400, box.height);
	if (!m) return { dropped: {
		text,
		box,
		reason: `does not fit its ${role} box`
	} };
	return { mark: textMark(m, {
		x: box.left + box.width * ax,
		y: box.top + box.height * ay
	}, ax, ay, style, role, key) };
}
/**
* `boxText` for many, with one size per size group (by default per role): the largest step at which every text of
* the group that fits its box at all does.
*/
function boxTexts(items) {
	const size = /* @__PURE__ */ new Map();
	const group = (it) => it.sizeGroup ?? it.role;
	for (const it of items) {
		const m = fit$1(it.text, it.style, it.box.width, 1e400, it.box.height);
		if (m) size.set(group(it), Math.min(size.get(group(it)) ?? 1e400, m.size));
	}
	const out = items.map((it) => boxText(it.text, {
		...it.style,
		size: size.get(group(it)) ?? it.style.size
	}, it.box, it.ax, it.ay, it.role, it.key));
	return {
		marks: out.flatMap((r) => "mark" in r ? [r.mark] : []),
		dropped: out.flatMap((r) => "dropped" in r ? [r.dropped] : [])
	};
}
/** Axis break marks: two short parallel slashes across an axis at (x, y), in a gap `gap` long; vertical by default. */
function breakMarks(x, y, gap, horizontal = false) {
	return [-gap / 4, gap / 4].map((d) => horizontal ? line$1({
		x: x + d - gap / 6,
		y: y + gap / 2
	}, {
		x: x + d + gap / 6,
		y: y - gap / 2
	}, "break") : line$1({
		x: x - gap / 2,
		y: y + d + gap / 6
	}, {
		x: x + gap / 2,
		y: y + d - gap / 6
	}, "break"));
}
/** A Harvey ball: an outlined disc, filled when whole, under a wedge for the done share clockwise from 12 o'clock. */
function harveyBall(c, r, done, color, key) {
	const f = Math.max(0, Math.min(1, done));
	const stroke = {
		color,
		weight: STROKE.axis
	};
	const disc = {
		kind: "disc",
		role: "harvey",
		key,
		disc: {
			...c,
			r
		},
		fill: f >= 1 ? color : COLORS.paper,
		stroke
	};
	if (f <= 0 || f >= 1) return [disc];
	return [disc, {
		kind: "rect",
		role: "harvey",
		key,
		rect: rectAt(c.x - r, c.y - r, 2 * r, 2 * r),
		preset: "Pie",
		adjustments: [270, (270 + f * 360) % 360],
		fill: color,
		stroke
	}];
}
/**
* A legend: a swatch and a name per entry, names wrapped to `maxWidth`. A column by default; `flow` sets the entries
* in rows, left to right, a new row when one is full.
*/
function legend(items, fs, maxWidth, flow = false) {
	const sw = em(fs, SPACE.swatch);
	const indent = sw + em(fs, SPACE.pad);
	const gap = em(fs, SPACE.pad);
	const across = em(fs, SPACE.gap);
	let [x, y, rowH, width] = [
		0,
		0,
		0,
		0
	];
	const rows = items.map((it) => {
		const m = measure(it.text, { size: fs }, maxWidth - indent);
		const w = indent + m.width;
		if (!flow || x > 0 && x + w > maxWidth) [x, y] = [0, y + (rowH ? rowH + gap : 0)];
		if (!flow || x === 0) rowH = 0;
		const at = {
			x,
			y
		};
		rowH = Math.max(rowH, m.height);
		width = Math.max(width, x + w);
		x += w + across;
		return {
			it,
			m,
			at
		};
	});
	const height = rows.length ? y + rowH : 0;
	const marks = (at) => rows.flatMap(({ it, m, at: o }) => {
		const y = at.y + o.y;
		const c = {
			x: at.x + o.x + sw / 2,
			y: y + lineHeight(fs) / 2
		};
		return [it.draw ? {
			kind: "group",
			name: it.text,
			role: "legend-swatch",
			key: it.text,
			marks: it.draw(c, sw)
		} : it.swatch === "circle" ? {
			kind: "disc",
			role: "legend-swatch",
			key: it.text,
			disc: {
				...c,
				r: sw / 2
			},
			fill: it.color
		} : {
			kind: "marker",
			role: "legend-swatch",
			key: it.text,
			at: c,
			shape: it.swatch,
			size: sw,
			color: it.color
		}, textMark(m, {
			x: at.x + o.x + indent,
			y
		}, 0, 0, {
			color: COLORS.ink,
			align: "left"
		}, "legend", it.text)];
	});
	return {
		width,
		height,
		marks
	};
}
/**
* Keeps the entries of a guide (marks sharing a key: a swatch and its name) whose text lies inside `room`; the
* others are dropped whole, with `reason`. For a legend taller or wider than the space it was given.
*/
function fitEntries(marks, room, reason) {
	const out = new Set(marks.filter((m) => m.kind === "text" && !contains(room, m.box)).map((m) => m.key ?? m));
	const dropped = marks.filter((m) => m.kind === "text" && out.has(m.key ?? m)).map((m) => ({
		text: m.lines.join(" "),
		box: m.box,
		reason
	}));
	return {
		marks: marks.filter((m) => !out.has(m.key ?? m)),
		dropped
	};
}
// src/core/chart/native.ts
/** The chart frame sits this far outside the plot, so the plot area can be pinned to an exact box. */
var CHART_INSET = 4;
/** A native PowerPoint bar/column chart whose plot fills `plot` exactly, with its axes hidden. */
function addNativeBars(slide, plot, categories, series, opts) {
	const chart = slide.shapes.addChart({
		type: opts.type,
		categories,
		series: [...series.map((s) => ({
			name: s.name,
			values: s.values
		})), ...(opts.lines ?? []).map((s) => ({
			name: s.name,
			values: s.values,
			chartType: "Line",
			...s.secondary ? { axisGroup: "Secondary" } : {}
		}))],
		legendPosition: "none",
		left: plot.left - CHART_INSET,
		top: plot.top - CHART_INSET,
		width: plot.width + 8,
		height: plot.height + 8
	}).getChart();
	chart.format.fill.clear();
	chart.format.border.clear();
	chart.plotArea.format.fill.clear();
	chart.plotArea.format.border.clear();
	chart.plotArea.set({
		insideLeft: 0,
		insideTop: 0,
		insideWidth: plot.width,
		insideHeight: plot.height
	});
	const { valueAxis, categoryAxis } = chart.axes;
	pin(valueAxis, [opts.min, opts.max]);
	if (opts.reverseValues) valueAxis.reversePlotOrder = true;
	if (opts.reverseCategories) categoryAxis.reversePlotOrder = true;
	categoryAxis.visible = false;
	if (opts.secondary) {
		pin(chart.axes.getItem("Value", "Secondary"), opts.secondary);
		chart.axes.getItem("Category", "Secondary").visible = false;
	}
	if (opts.lines?.length) chart.displayBlanksAs = opts.interpolate ? "Interplotted" : "NotPlotted";
	const stacked = opts.type.endsWith("Stacked");
	chart.series.items.forEach((ser, i) => {
		if (i >= series.length) return styleLine(ser, opts.lines[i - series.length]);
		const color = series[i]?.color;
		if (color) ser.format.fill.setSolidColor(color);
		else ser.format.fill.clear();
		ser.format.line.clear();
		series[i]?.pointColors?.forEach((c, pi) => {
			if (c === (color ?? null)) return;
			const fill = ser.points.getItemAt(pi).format.fill;
			if (c) fill.setSolidColor(c);
			else fill.clear();
		});
		ser.gapWidth = Math.round(Math.min(500, Math.max(0, opts.gapWidth)));
		ser.overlap = stacked ? 100 : 0;
	});
}
/** A native PowerPoint bubble chart pinned to `plot`; Office scales the largest bubble to a quarter of the shorter side. */
function addNativeBubbles(slide, plot, series, scale) {
	const scatter = series.some((s) => s.marker);
	const chart = slide.shapes.addChart({
		type: scatter ? "XYScatter" : "Bubble",
		series: series.map((s) => ({
			name: s.name,
			xValues: s.x,
			values: s.y,
			...scatter ? {} : { bubbleSizes: s.size }
		})),
		legendPosition: "none",
		left: plot.left - CHART_INSET,
		top: plot.top - CHART_INSET,
		width: plot.width + 8,
		height: plot.height + 8
	}).getChart();
	chart.format.fill.clear();
	chart.format.border.clear();
	chart.plotArea.format.fill.clear();
	chart.plotArea.format.border.clear();
	chart.plotArea.set({
		insideLeft: 0,
		insideTop: 0,
		insideWidth: plot.width,
		insideHeight: plot.height
	});
	const { valueAxis, categoryAxis } = chart.axes;
	categoryAxis.minimum = scale.xMin;
	categoryAxis.maximum = scale.xMax;
	valueAxis.minimum = scale.yMin;
	valueAxis.maximum = scale.yMax;
	valueAxis.majorGridlines.visible = false;
	categoryAxis.majorGridlines.visible = false;
	valueAxis.visible = false;
	categoryAxis.visible = false;
	chart.series.items.forEach((ser, i) => {
		if (scale.bubbleScale !== void 0 && !scatter) ser.bubbleScale = scale.bubbleScale;
		const color = series[i]?.color ?? "#1F5FD6";
		ser.format.line.clear();
		const marker = series[i]?.marker;
		if (!marker) {
			ser.format.fill.setSolidColor(color);
			return;
		}
		ser.markerStyle = marker;
		ser.markerSize = OFFICE.markerSize;
		ser.markerBackgroundColor = color;
		ser.markerForegroundColor = color;
	});
}
/** A native pie or doughnut filling `plot`, a square (Office shrinks an exploded pie to keep its pulled slice inside). */
function addNativePie(slide, plot, pie) {
	const chart = slide.shapes.addChart({
		type: pie.hole > 0 ? "Doughnut" : "Pie",
		categories: pie.slices.map((s) => s.label),
		series: [{
			name: "Share",
			values: pie.slices.map((s) => s.value)
		}],
		legendPosition: "none",
		left: plot.left - CHART_INSET,
		top: plot.top - CHART_INSET,
		width: plot.width + 8,
		height: plot.height + 8
	}).getChart();
	chart.format.fill.clear();
	chart.format.border.clear();
	chart.plotArea.format.fill.clear();
	chart.plotArea.format.border.clear();
	chart.plotArea.set({
		insideLeft: 0,
		insideTop: 0,
		insideWidth: plot.width,
		insideHeight: plot.height
	});
	const ser = chart.series.items[0];
	ser.firstSliceAngle = (Math.round(pie.firstAngle) % 360 + 360) % 360;
	if (pie.hole > 0) ser.doughnutHoleSize = Math.min(90, Math.max(10, pie.hole));
	ser.points.items.forEach((p, i) => {
		if (i === pie.pulled?.index) p.explosion = pie.pulled.percent;
		p.format.fill.setSolidColor(pie.slices[i].color);
		p.format.border.clear();
	});
}
var pin = (axis, [min, max]) => {
	axis.minimum = min;
	axis.maximum = max;
	axis.visible = false;
	axis.majorGridlines.visible = false;
};
/** A native line, XY-line or stacked area chart whose plot fills `plot` exactly, axes hidden. */
function addNativeLines(slide, plot, series, opts) {
	if (opts.secondary && series.every((s) => s.secondary)) {
		series = series.map((s) => ({
			...s,
			secondary: false
		}));
		opts = {
			...opts,
			primary: opts.secondary,
			secondary: void 0
		};
	}
	const areas = series.some((s) => s.area);
	const chart = slide.shapes.addChart({
		type: areas ? "AreaStacked" : opts.x ? "XYScatterLines" : "Line",
		...opts.x ? {} : { categories: opts.categories },
		series: series.map((s) => ({
			name: s.name,
			values: s.values,
			...opts.x ? { xValues: opts.x.values } : {},
			...areas && !s.area ? { chartType: "Line" } : {},
			...s.secondary ? { axisGroup: "Secondary" } : {}
		})),
		legendPosition: "none",
		left: plot.left - CHART_INSET,
		top: plot.top - CHART_INSET,
		width: plot.width + 8,
		height: plot.height + 8
	}).getChart();
	chart.displayBlanksAs = opts.interpolate ? "Interplotted" : "NotPlotted";
	chart.format.fill.clear();
	chart.format.border.clear();
	chart.plotArea.format.fill.clear();
	chart.plotArea.format.border.clear();
	chart.plotArea.set({
		insideLeft: 0,
		insideTop: 0,
		insideWidth: plot.width,
		insideHeight: plot.height
	});
	const { valueAxis, categoryAxis } = chart.axes;
	if (opts.log) {
		valueAxis.scaleType = "Logarithmic";
		valueAxis.logBase = 10;
	}
	pin(valueAxis, opts.primary);
	if (opts.x) pin(categoryAxis, [opts.x.min, opts.x.max]);
	else categoryAxis.isBetweenCategories = !opts.edges;
	categoryAxis.visible = false;
	if (opts.secondary) {
		pin(chart.axes.getItem("Value", "Secondary"), opts.secondary);
		chart.axes.getItem("Category", "Secondary").visible = false;
	}
	chart.series.items.forEach((ser, i) => {
		const s = series[i];
		if (!s.area) return styleLine(ser, s);
		ser.format.fill.setSolidColor(s.color);
		ser.format.line.clear();
	});
}
function styleLine(ser, s) {
	if (s.weight === 0) ser.format.line.clear();
	else {
		ser.format.line.color = s.color;
		ser.format.line.weight = s.weight ?? 1;
		ser.format.line.lineStyle = s.dash ? "Dash" : "Continuous";
	}
	ser.markerStyle = s.marker ?? "None";
	if (s.marker && s.marker !== "None") {
		ser.markerSize = s.markerSize ?? 5;
		ser.markerBackgroundColor = s.color;
		ser.markerForegroundColor = s.color;
	}
	ser.smooth = Boolean(s.smooth);
}
// src/core/chart/emit.ts
var SHAPE = {
	circle: "Ellipse",
	square: "Rectangle",
	diamond: "Diamond",
	triangle: "Triangle"
};
function addMarker(slide, at, shape, color, size) {
	const m = slide.shapes.addGeometricShape(SHAPE[shape], {
		left: at.x - size / 2,
		top: at.y - size / 2,
		width: size,
		height: size
	});
	m.fill.setSolidColor(color);
	m.lineFormat.visible = false;
}
var ALIGN = {
	left: "Left",
	center: "Center",
	right: "Right"
};
var PRESET_DASH = {
	dash: "dash",
	longDash: "lgDash"
};
function addLine(slide, a, b, stroke) {
	const l = slide.shapes.addLine("Straight", {
		left: Math.min(a.x, b.x),
		top: Math.min(a.y, b.y),
		width: Math.abs(b.x - a.x),
		height: Math.abs(b.y - a.y)
	});
	if ((b.x - a.x) * (b.y - a.y) < 0) l.flip("Vertical");
	l.lineFormat.color = stroke.color;
	l.lineFormat.weight = stroke.weight;
	if (stroke.dash) l.lineFormat.presetDash = PRESET_DASH[stroke.dash];
	if (stroke.arrow) {
		const end = (b.x - a.x || b.y - a.y) >= 0;
		Object.assign(l.lineFormat, end ? {
			endArrowheadStyle: "Triangle",
			endArrowheadLength: "Medium",
			endArrowheadWidth: "Medium"
		} : {
			beginArrowheadStyle: "Triangle",
			beginArrowheadLength: "Medium",
			beginArrowheadWidth: "Medium"
		});
	}
	return l;
}
function emitMark(slide, m) {
	let shape;
	switch (m.kind) {
		case "group":
			for (const c of m.marks) emitMark(slide, c);
			return;
		case "line":
			shape = addLine(slide, m.seg[0], m.seg[1], m.stroke);
			break;
		case "path": {
			if (!m.fill) {
				const stroke = m.stroke;
				if (stroke) m.points.slice(1).forEach((p, i) => addLine(slide, m.points[i], p, stroke));
				return;
			}
			const [first, ...rest] = m.points;
			if (!first) return;
			const fb = slide.shapes.buildFreeform("Corner", first.x, first.y);
			for (const p of rest) fb.addNodes("Line", "Corner", p.x, p.y);
			fb.closeFigure();
			const s = fb.convertToShape();
			s.fill.setSolidColor(m.fill);
			if (m.opacity !== void 0) s.fill.transparency = 1 - m.opacity;
			if (m.stroke) {
				s.lineFormat.color = m.stroke.color;
				s.lineFormat.weight = m.stroke.weight;
			} else s.lineFormat.visible = false;
			shape = s;
			break;
		}
		case "rect":
		case "disc": {
			const box = m.kind === "rect" ? m.rect : {
				left: m.disc.x - m.disc.r,
				top: m.disc.y - m.disc.r,
				width: 2 * m.disc.r,
				height: 2 * m.disc.r
			};
			const preset = m.kind === "rect" ? m.preset ?? "Rectangle" : "Ellipse";
			const s = slide.shapes.addGeometricShape(preset, box);
			if (m.kind === "rect") {
				m.adjustments?.forEach((v, i) => s.adjustments.set(i, v));
				if (m.rotation) s.rotation = m.rotation;
			}
			const fill = s.fill;
			if (m.kind === "rect" && m.hatch && fill.setPatternFill) fill.setPatternFill({
				pattern: "LightDownwardDiagonal",
				foregroundColor: m.hatch,
				backgroundColor: "#FFFFFF"
			});
			else if (m.fill) s.fill.setSolidColor(m.fill);
			else s.fill.clear();
			if (m.stroke) {
				s.lineFormat.color = m.stroke.color;
				s.lineFormat.weight = m.stroke.weight;
				if (m.stroke.dash) s.lineFormat.presetDash = PRESET_DASH[m.stroke.dash];
			} else s.lineFormat.visible = false;
			shape = s;
			break;
		}
		case "marker":
			addMarker(slide, m.at, m.shape, m.color, m.size);
			return;
		case "text": {
			const tb = slide.shapes.addTextBox(m.lines.join("\n"), m.box);
			tb.fill.clear();
			tb.lineFormat.visible = false;
			const tf = tb.textFrame;
			tf.leftMargin = tf.rightMargin = tf.topMargin = tf.bottomMargin = 0;
			tf.wordWrap = false;
			tf.verticalAlignment = "Top";
			tf.textRange.paragraphFormat.horizontalAlignment = ALIGN[m.style.align ?? "center"];
			Object.assign(tf.textRange.font, {
				name: THEME_FONT,
				size: m.style.size,
				color: m.style.color,
				bold: m.style.bold ?? false
			});
			let at = 0;
			for (const line of m.runs ?? []) {
				for (const r of line) {
					if (r.bold && !m.style.bold) tf.textRange.getSubstring(at, r.text.length).font.bold = true;
					at += r.text.length;
				}
				at += 1;
			}
			if (m.rotation) tb.rotation = m.rotation;
			shape = tb;
			break;
		}
		case "native":
			if (m.chart.type === "bubble") addNativeBubbles(slide, m.plot, m.chart.series, m.chart.axes);
			else if (m.chart.type === "pie") addNativePie(slide, m.plot, m.chart);
			else if (m.chart.type === "lines") addNativeLines(slide, m.plot, m.chart.series, m.chart.options);
			else addNativeBars(slide, m.plot, m.chart.categories, m.chart.series, m.chart.options);
			return;
	}
	if (m.name && shape) shape.name = m.name;
}
/** Draws a scene on a slide, its origin at the slide's `at`. */
function emit(scene, slide, at = {
	x: 0,
	y: 0
}) {
	for (const m of scene.marks) emitMark(slide, at.x || at.y ? translate(m, at.x, at.y) : m);
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/util.js
function getEnumValues(entries) {
	const numericValues = Object.values(entries).filter((v) => typeof v === "number");
	return Object.entries(entries).filter(([k, _]) => numericValues.indexOf(+k) === -1).map(([_, v]) => v);
}
function joinValues(array, separator = "|") {
	return array.map((val) => stringifyPrimitive(val)).join(separator);
}
function jsonStringifyReplacer(_, value) {
	if (typeof value === "bigint") return value.toString();
	return value;
}
var Cached = class {
	constructor(getter) {
		this._getter = getter;
		this._value = void 0;
	}
	get value() {
		const getter = this._getter;
		if (getter !== void 0) {
			this._value = getter();
			this._getter = void 0;
		}
		return this._value;
	}
};
function cached(getter) {
	return new Cached(getter);
}
function nullish(input) {
	return input === null || input === void 0;
}
function cleanRegex(source) {
	const start = source.startsWith("^") ? 1 : 0;
	const end = source.endsWith("$") ? source.length - 1 : source.length;
	return source.slice(start, end);
}
function floatSafeRemainder(val, step) {
	const ratio = val / step;
	const roundedRatio = Math.round(ratio);
	const tolerance = 4 * Number.EPSILON * Math.max(Math.abs(ratio), 1);
	if (Math.abs(ratio - roundedRatio) < tolerance) return 0;
	return ratio - roundedRatio;
}
function assignProp(target, prop, value) {
	Object.defineProperty(target, prop, {
		value,
		writable: true,
		enumerable: true,
		configurable: true
	});
}
/**
* Whichever object a def's `shape` currently answers from: the one the caller passed until the first read, the frozen copy after it.
*
* Its keys and descriptors read without invoking anything, which is what lets a discriminated union check its discriminator, and the cycle walk read a shape, without resolving a getter that references the schema being constructed. A def that answers `shape` from an accessor of its own has none.
*/
function rawShape(def) {
	const desc = Object.getOwnPropertyDescriptor(def, "shape");
	return desc?.get ? desc.get.raw : desc?.value;
}
function sourceShape(schema) {
	return rawShape(schema._zod.def) ?? schema._zod.def.shape;
}
function deferProp(target, key, getter) {
	Object.defineProperty(target, key, {
		get() {
			const value = getter();
			assignProp(this, key, value);
			return value;
		},
		enumerable: true,
		configurable: true
	});
}
function putProp(target, key, value) {
	if (key in target) assignProp(target, key, value);
	else target[key] = value;
}
/**
* Copies `keys` of `source`'s shape onto `target`, each value passed through `wrap`.
*
* A key the source has resolved is copied through now, so the derived shape states it outright and nothing has to resolve it to learn what it holds. A key the source still defers stays deferred, and reads back through the source's own `shape`, so it resolves once and both shapes get that one schema.
*/
function mirrorShape(target, source, keys, wrap) {
	const raw = sourceShape(source);
	for (const key of keys) {
		const desc = Object.getOwnPropertyDescriptor(raw, key);
		if (!desc.enumerable) continue;
		if (desc.get) deferProp(target, key, () => {
			const value = source._zod.def.shape[key];
			return wrap ? wrap(value, key) : value;
		});
		else putProp(target, key, wrap ? wrap(desc.value, key) : desc.value);
	}
}
function mirrorProps(target, source) {
	for (const key of Reflect.ownKeys(source)) {
		const desc = Object.getOwnPropertyDescriptor(source, key);
		if (!desc.enumerable) continue;
		if (desc.get) deferProp(target, key, () => source[key]);
		else putProp(target, key, desc.value);
	}
}
function mergeDefs(...defs) {
	const mergedDescriptors = {};
	for (const def of defs) {
		const descriptors = Object.getOwnPropertyDescriptors(def);
		Object.assign(mergedDescriptors, descriptors);
	}
	return Object.defineProperties({}, mergedDescriptors);
}
function esc(str) {
	return JSON.stringify(str);
}
function slugify(input) {
	return input.toLowerCase().trim().replace(/[^\w\s-]/g, "").replace(/[\s_-]+/g, "-").replace(/^-+|-+$/g, "");
}
var captureStackTrace = "captureStackTrace" in Error ? Error.captureStackTrace : (..._args) => {};
function isObject(data) {
	return typeof data === "object" && data !== null && !Array.isArray(data);
}
var allowsEval = /* @__PURE__*/ cached(() => {
	if (globalConfig.jitless) return false;
	if (typeof navigator !== "undefined" && navigator?.userAgent?.includes("Cloudflare")) return false;
	try {
		new Function("");
		return true;
	} catch (_) {
		return false;
	}
});
function isPlainObject(o) {
	if (isObject(o) === false) return false;
	const ctor = o.constructor;
	if (ctor === void 0) return true;
	if (typeof ctor !== "function") return true;
	const prot = ctor.prototype;
	if (isObject(prot) === false) return false;
	if (Object.prototype.hasOwnProperty.call(prot, "isPrototypeOf") === false) return false;
	return true;
}
function shallowClone(o) {
	if (isPlainObject(o)) return { ...o };
	if (Array.isArray(o)) return [...o];
	if (o instanceof Map) return new Map(o);
	if (o instanceof Set) return new Set(o);
	return o;
}
var propertyKeyTypes = /* @__PURE__*/ new Set([
	"string",
	"number",
	"symbol"
]);
function escapeRegex(str) {
	return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
function clone(inst, def, params) {
	const cl = new inst._zod.constr(def ?? inst._zod.def);
	if (!def || params?.parent) cl._zod.parent = inst;
	return cl;
}
function normalizeParams(_params) {
	const params = _params;
	if (!params) return {};
	if (typeof params === "string") return { error: () => params };
	if (params?.message !== void 0) {
		if (params?.error !== void 0) throw new Error("Cannot specify both `message` and `error` params");
		params.error = params.message;
	}
	delete params.message;
	if (typeof params.error === "string") return {
		...params,
		error: () => params.error
	};
	return params;
}
function stringifyPrimitive(value) {
	if (typeof value === "bigint") return value.toString() + "n";
	if (typeof value === "string") return `"${value}"`;
	return `${value}`;
}
function optionalKeys(shape) {
	return Object.keys(shape).filter((k) => {
		return shape[k]._zod.optin !== void 0 && shape[k]._zod.optout === "optional";
	});
}
var NUMBER_FORMAT_RANGES = /*@__PURE__*/ (() => ({
	safeint: [Number.MIN_SAFE_INTEGER, Number.MAX_SAFE_INTEGER],
	int32: [-0x80000000, 0x7fffffff],
	uint32: [0, 0xffffffff],
	float32: [-34028234663852886e22, 34028234663852886e22],
	float64: [-Number.MAX_VALUE, Number.MAX_VALUE]
}))();
var BIGINT_FORMAT_RANGES = {
	int64: [/* @__PURE__*/ BigInt("-9223372036854775808"), /* @__PURE__*/ BigInt("9223372036854775807")],
	uint64: [/* @__PURE__*/ BigInt(0), /* @__PURE__*/ BigInt("18446744073709551615")]
};
function pick(schema, mask) {
	const currDef = schema._zod.def;
	const checks = currDef.checks;
	if (checks && checks.length > 0) throw new Error(".pick() cannot be used on object schemas containing refinements");
	const newShape = {};
	mirrorShape(newShape, schema, maskedKeys(schema, mask));
	return clone(schema, mergeDefs(currDef, {
		shape: newShape,
		checks: []
	}));
}
function maskedKeys(schema, mask) {
	const raw = sourceShape(schema);
	const keys = [];
	for (const key of Reflect.ownKeys(mask)) {
		if (!Object.getOwnPropertyDescriptor(raw, key)?.enumerable) throw new Error(`Unrecognized key: "${String(key)}"`);
		if (mask[key]) keys.push(key);
	}
	return keys;
}
function omit(schema, mask) {
	const currDef = schema._zod.def;
	const checks = currDef.checks;
	if (checks && checks.length > 0) throw new Error(".omit() cannot be used on object schemas containing refinements");
	const omitted = new Set(maskedKeys(schema, mask));
	const newShape = {};
	mirrorShape(newShape, schema, Reflect.ownKeys(sourceShape(schema)).filter((key) => !omitted.has(key)));
	return clone(schema, mergeDefs(currDef, {
		shape: newShape,
		checks: []
	}));
}
function extend(schema, shape) {
	if (!isPlainObject(shape)) throw new Error("Invalid input to extend: expected a plain object");
	const checks = schema._zod.def.checks;
	if (checks && checks.length > 0) {
		const existingShape = sourceShape(schema);
		for (const key of Reflect.ownKeys(shape)) if (Object.getOwnPropertyDescriptor(existingShape, key) !== void 0) throw new Error("Cannot overwrite keys on object schemas containing refinements. Use `.safeExtend()` instead.");
	}
	return clone(schema, mergeDefs(schema._zod.def, { shape: extended(schema, shape) }));
}
function extended(schema, shape) {
	const newShape = {};
	mirrorShape(newShape, schema, Reflect.ownKeys(sourceShape(schema)));
	mirrorProps(newShape, shape);
	return newShape;
}
function safeExtend(schema, shape) {
	if (!isPlainObject(shape)) throw new Error("Invalid input to safeExtend: expected a plain object");
	return clone(schema, mergeDefs(schema._zod.def, { shape: extended(schema, shape) }));
}
function merge(a, b) {
	if (!b?._zod?.def) throw new Error("Invalid input to merge: expected an object schema. To merge a plain shape, use `.extend()`.");
	if (a._zod.def.checks?.length) throw new Error(".merge() cannot be used on object schemas containing refinements. Use .safeExtend() instead.");
	const newShape = {};
	mirrorShape(newShape, a, Reflect.ownKeys(sourceShape(a)));
	mirrorShape(newShape, b, Reflect.ownKeys(sourceShape(b)));
	return clone(a, mergeDefs(a._zod.def, {
		shape: newShape,
		get catchall() {
			return b._zod.def.catchall;
		},
		checks: b._zod.def.checks ?? []
	}));
}
function partial(Class, schema, mask, name = "partial") {
	const checks = schema._zod.def.checks;
	if (checks && checks.length > 0) throw new Error(`.${name}() cannot be used on object schemas containing refinements`);
	const selected = mask ? new Set(maskedKeys(schema, mask)) : void 0;
	const newShape = {};
	mirrorShape(newShape, schema, Reflect.ownKeys(sourceShape(schema)), Class && ((value, key) => selected && !selected.has(key) ? value : new Class({
		type: "optional",
		innerType: value
	})));
	return clone(schema, mergeDefs(schema._zod.def, {
		shape: newShape,
		checks: []
	}));
}
function required(Class, schema, mask) {
	const selected = mask ? new Set(maskedKeys(schema, mask)) : void 0;
	const newShape = {};
	mirrorShape(newShape, schema, Reflect.ownKeys(sourceShape(schema)), (value, key) => selected && !selected.has(key) ? value : new Class({
		type: "nonoptional",
		innerType: value
	}));
	return clone(schema, mergeDefs(schema._zod.def, { shape: newShape }));
}
function aborted(x, startIndex = 0) {
	if (x.aborted === true) return true;
	for (let i = startIndex; i < x.issues.length; i++) if (x.issues[i]?.continue !== true) return true;
	return false;
}
function explicitlyAborted(x, startIndex = 0) {
	if (x.aborted === true) return true;
	for (let i = startIndex; i < x.issues.length; i++) if (x.issues[i]?.continue === false) return true;
	return false;
}
function prefixIssues(path, issues) {
	return issues.map((iss) => {
		var _a;
		(_a = iss).path ?? (_a.path = []);
		iss.path.unshift(path);
		return iss;
	});
}
function unwrapMessage(message) {
	return typeof message === "string" ? message : message?.message;
}
/** The leading size checks of `defChecks` that set an upper bound, each paired with it. */
function sizeCaps(defChecks) {
	const caps = [];
	for (const ch of defChecks ?? []) {
		const d = ch._zod.def;
		if (!/_(length|size)$|_equals$/.test(d.check)) break;
		const max = d.maximum ?? d.length ?? d.size;
		if (max >= 0) caps.push([max, ch]);
	}
	return caps;
}
function attachSchema(issues, start, inst) {
	var _a;
	for (let i = start; i < issues.length; i++) (_a = issues[i]).schema ?? (_a.schema = inst);
}
function finalizeIssue(iss, ctx, config) {
	var _a;
	const traits = iss.inst?._zod?.traits;
	if (traits?.has("$ZodType")) {
		if (traits.has("$ZodCheck")) (_a = iss).schema ?? (_a.schema = iss.inst);
		else iss.schema = iss.inst;
	}
	const schemaError = iss.schema !== iss.inst ? iss.schema?._zod.def?.error : void 0;
	const message = iss.message ? iss.message : unwrapMessage(iss.inst?._zod.def?.error?.(iss)) ?? unwrapMessage(schemaError?.(iss)) ?? unwrapMessage(ctx?.error?.(iss)) ?? unwrapMessage(config.customError?.(iss)) ?? unwrapMessage(config.localeError?.(iss)) ?? "Invalid input";
	const full = {};
	for (const k of Object.keys(iss)) {
		if (k === "inst" || k === "schema" || k === "continue" || k === "input" || k === "__proto__") continue;
		full[k] = iss[k];
	}
	full.path ?? (full.path = []);
	full.message = message;
	if (ctx?.reportInput) full.input = iss.input;
	return full;
}
var highSurrogate = /[\uD800-\uDBFF]/;
function codePointLength(str) {
	const units = str.length;
	if (!highSurrogate.test(str)) return units;
	let count = units;
	for (let i = 0; i < units - 1; i++) if ((str.charCodeAt(i) & 64512) === 55296 && (str.charCodeAt(i + 1) & 64512) === 56320) {
		count--;
		i++;
	}
	return count;
}
function getLengthableOrigin(input) {
	if (Array.isArray(input)) return "array";
	if (typeof input === "string") return "string";
	return "unknown";
}
function parsedType(data) {
	const t = typeof data;
	switch (t) {
		case "number": return Number.isNaN(data) ? "nan" : "number";
		case "object": {
			if (data === null) return "null";
			if (Array.isArray(data)) return "array";
			const obj = data;
			if (obj && Object.getPrototypeOf(obj) !== Object.prototype && "constructor" in obj && obj.constructor) return obj.constructor.name;
		}
	}
	return t;
}
function issue(...args) {
	const [iss, input, inst] = args;
	if (typeof iss === "string") return {
		message: iss,
		code: "custom",
		input,
		inst
	};
	return { ...iss };
}
/**
* Installs a trait's members on its prototype. Each value builds that member for the instance on first read; the built value shadows the accessor as an own property, so a detached `const { parse } = schema` keeps working.
*
* Call this from a `proto` initializer, which runs once per prototype — never per instance.
*/
function members(proto, table) {
	for (const key in table) {
		const desc = Object.getOwnPropertyDescriptor(table, key);
		if (desc.get) Object.defineProperty(proto, key, {
			...desc,
			enumerable: false
		});
		else defineBound(proto, key, desc.value);
	}
}
/** Shadows a prototype member with an own value, so a getter that builds from the instance runs once. */
function own(inst, key, value, enumerable = true) {
	Object.defineProperty(inst, key, {
		configurable: true,
		writable: true,
		enumerable,
		value
	});
	return value;
}
/** Like {@link own}, for a member that was never an own data property and has to stay out of `Object.keys`. */
function hide(inst, key, value) {
	return own(inst, key, value, false);
}
/** Adds members a table derives from the instance: each builds on first read and shadows as own data, and assignment shadows the same way, as when these were own properties. */
/* @__NO_SIDE_EFFECTS__ */
function derived(computes, table) {
	for (const key in computes) {
		const compute = computes[key];
		Object.defineProperty(table, key, {
			configurable: true,
			enumerable: true,
			get() {
				return own(this, key, compute(this));
			},
			set(value) {
				own(this, key, value);
			}
		});
	}
	return table;
}
function defineBound(proto, key, fn) {
	Object.defineProperty(proto, key, {
		configurable: true,
		get() {
			return this == null ? fn : own(this, key, fn.bind(this));
		},
		set(value) {
			own(this, key, value);
		}
	});
}
/** Returns the prototype to install on, or `undefined` if this group is already installed on it. */
function claim(inst, sentinel) {
	const proto = Object.getPrototypeOf(inst);
	return sentinel in proto ? void 0 : proto;
}
var installing;
var broke = false;
var breaker = {
	configurable: true,
	get() {
		broke = true;
	}
};
/**
* Installs a lazily-derived internal on the `_zod` prototype of `inst`'s
* constructor, computed from the internals object itself and cached there on
* first read. One accessor per constructor rather than one per instance.
*/
function defineLazyInternal(inst, key, compute) {
	const proto = Object.getPrototypeOf(inst._zod);
	if (key in proto && installing !== inst._zod) {
		installing = void 0;
		return;
	}
	installing = inst._zod;
	Object.defineProperty(proto, key, {
		configurable: true,
		get() {
			Object.defineProperty(this, key, breaker);
			const outer = broke;
			broke = false;
			try {
				const value = compute(this);
				if (broke) delete this[key];
				else Object.defineProperty(this, key, {
					configurable: true,
					writable: true,
					value
				});
				broke = broke || outer;
				return value;
			} catch (err) {
				delete this[key];
				broke = broke || outer;
				throw err;
			}
		},
		set(value) {
			Object.defineProperty(this, key, {
				configurable: true,
				writable: true,
				value
			});
		}
	});
}
/**
* Installs `key` on `inst`'s prototype, computed by `make` on first read and cached there as an own
* data property. One accessor per constructor rather than one per instance, because an own accessor
* puts every instance after the first into v8 dictionary mode. The key doubles as the sentinel.
*/
function installLazyProp(inst, key, make, enumerable) {
	const proto = claim(inst, key);
	if (!proto) return;
	Object.defineProperty(proto, key, {
		configurable: true,
		get() {
			const desc = {
				configurable: true,
				writable: true,
				enumerable,
				value: void 0
			};
			Object.defineProperty(this, key, desc);
			desc.value = make(this);
			Object.defineProperty(this, key, desc);
			return desc.value;
		},
		set(value) {
			Object.defineProperty(this, key, {
				configurable: true,
				writable: true,
				enumerable,
				value
			});
		}
	});
}
/** Marks the thunk `_catch` synthesises for a constant catch value. `Function.length` cannot tell that thunk from a user callback — rest and defaulted parameters both report arity 0 — and a user callback reads `ctx.error`, whose issues only finalize correctly against the caller's per-parse error map. Provenance can say what arity cannot. A plain string key rather than `Symbol.for`, whose call at module scope no bundler can prove pure — the same shape that anchored `urlCanParse` into every build. */
var CONSTANT_CATCH = "~constantCatch";
/** Wraps a constant catch value in a thunk tagged with {@link CONSTANT_CATCH}. */
function constantCatch(value) {
	const fn = () => value;
	fn[CONSTANT_CATCH] = true;
	return fn;
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/core.js
var _a$1;
var _zodDesc = {
	value: void 0,
	enumerable: false
};
var _E = "captureStackTrace" in Error ? Error : null;
function newError(Definition) {
	const E = _E;
	if (E) {
		const saved = E.stackTraceLimit;
		if (typeof saved === "number") {
			try {
				E.stackTraceLimit = 0;
			} catch {
				_E = null;
				return new Definition();
			}
			try {
				return new Definition();
			} finally {
				E.stackTraceLimit = saved;
			}
		}
	}
	return new Definition();
}
/* @__NO_SIDE_EFFECTS__ */
function $constructor(name, initializer, proto, params) {
	const zodProto = {};
	function Internals(def) {
		this.def = def;
		this.constr = _;
		this.traits = /* @__PURE__ */ new Set();
	}
	Internals.prototype = zodProto;
	const protoMembers = proto;
	const initialized = protoMembers && /* @__PURE__ */ new WeakSet();
	function init(inst, def) {
		if (!inst._zod) {
			_zodDesc.value = new Internals(def);
			try {
				Object.defineProperty(inst, "_zod", _zodDesc);
			} finally {
				_zodDesc.value = void 0;
			}
		} else if (inst._zod.traits.has(name)) return;
		inst._zod.traits.add(name);
		initializer(inst, def);
		if (initialized) {
			const own = Object.getPrototypeOf(inst);
			const ctorProto = inst._zod.constr.prototype;
			let up = own;
			while (up && up !== ctorProto) up = Object.getPrototypeOf(up);
			const target = up ?? own;
			if (!initialized.has(target)) {
				initialized.add(target);
				members(target, protoMembers);
			}
		}
		const proto = _.prototype;
		for (const k in proto) {
			if (!Object.prototype.hasOwnProperty.call(proto, k)) continue;
			if (!(k in inst)) inst[k] = proto[k].bind(inst);
		}
	}
	const Parent = params?.Parent ?? Object;
	class Definition extends Parent {}
	Object.defineProperty(Definition, "name", { value: name });
	function _(def) {
		const inst = params?.Parent ? newError(Definition) : this;
		init(inst, def);
		const deferred = inst._zod.deferred;
		if (deferred) {
			for (const fn of deferred) fn();
			inst._zod.deferred = void 0;
		}
		const pp = globalThis.__zod_globalConfig?.postProcessor;
		if (pp) pp(inst);
		return inst;
	}
	Object.defineProperty(_, "init", { value: init });
	Object.defineProperty(_, Symbol.hasInstance, { value: (inst) => {
		if (params?.Parent && inst instanceof params.Parent) return true;
		return inst?._zod?.traits?.has(name);
	} });
	Object.defineProperty(_, "name", { value: name });
	return _;
}
var $ZodAsyncError = class extends Error {
	constructor() {
		super(`Encountered Promise during synchronous parse. Use .parseAsync() instead.`);
	}
};
var $ZodEncodeError = class extends Error {
	constructor(name) {
		super(`Encountered unidirectional transform during encode: ${name}`);
		this.name = "ZodEncodeError";
	}
};
(_a$1 = globalThis).__zod_globalConfig ?? (_a$1.__zod_globalConfig = {});
var globalConfig = globalThis.__zod_globalConfig;
function config(newConfig) {
	if (newConfig) Object.assign(globalConfig, newConfig);
	return globalConfig;
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/errors.js
function _getMessage() {
	const internals = this._zod;
	internals.message ?? (internals.message = JSON.stringify(internals.def, jsonStringifyReplacer, 2));
	return internals.message;
}
function _setMessage(value) {
	this._zod.message = value;
}
var _messageDesc = {
	get: _getMessage,
	set: _setMessage,
	enumerable: true,
	configurable: true
};
var _issuesDesc = {
	value: void 0,
	enumerable: false
};
var _installedToString = /* @__PURE__ */ new WeakSet([Object.prototype, Error.prototype]);
var initializer$1 = (inst, def) => {
	inst.name = "$ZodError";
	_issuesDesc.value = def;
	Object.defineProperty(inst, "issues", _issuesDesc);
	_issuesDesc.value = void 0;
	Object.defineProperty(inst, "message", _messageDesc);
	const proto = Object.getPrototypeOf(inst);
	if (!_installedToString.has(proto)) {
		_installedToString.add(proto);
		Object.defineProperty(proto, "toString", {
			configurable: true,
			enumerable: false,
			get() {
				const value = () => this.message;
				Object.defineProperty(this, "toString", {
					value,
					configurable: true,
					writable: true
				});
				return value;
			},
			set(value) {
				Object.defineProperty(this, "toString", {
					value,
					configurable: true,
					writable: true
				});
			}
		});
	}
};
var $ZodError = /* @__PURE__ */ $constructor("$ZodError", initializer$1);
/** Get-or-create `obj[key]` as an own data property. A path segment naming an inherited member
* ("toString", "constructor") would otherwise read through to the prototype, and assigning
* "__proto__" would hit the setter instead of creating a key. */
function node(obj, key, make) {
	if (!Object.prototype.hasOwnProperty.call(obj, key)) {
		if (key === "__proto__") Object.defineProperty(obj, key, {
			value: make(),
			writable: true,
			enumerable: true,
			configurable: true
		});
		else obj[key] = make();
	}
	return obj[key];
}
function flattenError(error, mapper = (issue) => issue.message) {
	const fieldErrors = {};
	const formErrors = [];
	for (const sub of error.issues) if (sub.path.length > 0) node(fieldErrors, sub.path[0], () => []).push(mapper(sub));
	else formErrors.push(mapper(sub));
	return {
		formErrors,
		fieldErrors
	};
}
function formatError(error, mapper = (issue) => issue.message) {
	const fieldErrors = { _errors: [] };
	const processError = (error, path = []) => {
		for (const issue of error.issues) if (issue.code === "invalid_union" && issue.errors.length) issue.errors.map((issues) => processError({ issues }, [...path, ...issue.path]));
		else if (issue.code === "invalid_key") processError({ issues: issue.issues }, [...path, ...issue.path]);
		else if (issue.code === "invalid_element") processError({ issues: issue.issues }, [...path, ...issue.path]);
		else {
			const fullpath = [...path, ...issue.path];
			if (fullpath.length === 0) fieldErrors._errors.push(mapper(issue));
			else {
				let curr = fieldErrors;
				let i = 0;
				while (i < fullpath.length) {
					const el = fullpath[i];
					const terminal = i === fullpath.length - 1;
					if (el === "_errors") {
						if (terminal) curr._errors.push(mapper(issue));
						i++;
						continue;
					}
					if (!Object.prototype.hasOwnProperty.call(curr, el)) Object.defineProperty(curr, el, {
						value: { _errors: [] },
						enumerable: true,
						writable: true,
						configurable: true
					});
					const node = curr[el];
					if (terminal) node._errors.push(mapper(issue));
					curr = node;
					i++;
				}
			}
		}
	};
	processError(error);
	return fieldErrors;
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/parse.js
function finalizeParams(callee, params) {
	return {
		callee: params?.callee ?? callee,
		Err: params?.Err
	};
}
var _parse = (_Err) => {
	const fn = (schema, value, _ctx, _params) => {
		const ctx = _ctx ? {
			..._ctx,
			async: false
		} : { async: false };
		const result = schema._zod.run({
			value,
			issues: []
		}, ctx);
		if (result instanceof Promise) throw new $ZodAsyncError();
		if (result.issues.length) {
			const e = new ((_params?.Err) ?? _Err)(result.issues.map((iss) => finalizeIssue(iss, ctx, config())));
			captureStackTrace(e, _params?.callee ?? fn);
			throw e;
		}
		return result.value;
	};
	return fn;
};
var _parseAsync = (_Err) => {
	const fn = async (schema, value, _ctx, params) => {
		const ctx = _ctx ? {
			..._ctx,
			async: true
		} : { async: true };
		let result = schema._zod.run({
			value,
			issues: []
		}, ctx);
		if (result instanceof Promise) result = await result;
		if (result.issues.length) {
			const e = new ((params?.Err) ?? _Err)(result.issues.map((iss) => finalizeIssue(iss, ctx, config())));
			captureStackTrace(e, params?.callee ?? fn);
			throw e;
		}
		return result.value;
	};
	return fn;
};
var _safeParse = (_Err) => (schema, value, _ctx) => {
	const ctx = _ctx ? {
		..._ctx,
		async: false
	} : { async: false };
	const result = schema._zod.run({
		value,
		issues: []
	}, ctx);
	if (result instanceof Promise) throw new $ZodAsyncError();
	return result.issues.length ? failure(_Err, result.issues, ctx) : {
		success: true,
		data: result.value
	};
};
function failure(Err, issues, ctx) {
	let error;
	return {
		success: false,
		get error() {
			if (!error) {
				error = new Err(issues.map((iss) => finalizeIssue(iss, ctx, config())));
				issues = void 0;
				ctx = void 0;
			}
			return error;
		},
		set error(e) {
			error = e;
			issues = void 0;
			ctx = void 0;
		}
	};
}
var _safeParseAsync = (_Err) => async (schema, value, _ctx) => {
	const ctx = _ctx ? {
		..._ctx,
		async: true
	} : { async: true };
	let result = schema._zod.run({
		value,
		issues: []
	}, ctx);
	if (result instanceof Promise) result = await result;
	return result.issues.length ? failure(_Err, result.issues, ctx) : {
		success: true,
		data: result.value
	};
};
var COMPILE_INVALID = /* @__PURE__ */ Symbol.for("zod.compile.invalid");
var COMPILE_FALLBACK = /* @__PURE__ */ Symbol.for("zod.compile.fallback");
var validate = ((schema, value, _ctx) => {
	const validator = schema._zod.bag.validator;
	if (validator !== void 0) {
		if (validator(value) !== COMPILE_INVALID) return true;
		if (validator.definite === true && _ctx === void 0) return false;
	}
	return validateFallback(schema, value, _ctx);
});
function validateFallback(schema, value, _ctx) {
	const ctx = _ctx ? {
		..._ctx,
		async: false,
		abortEarly: true
	} : {
		async: false,
		abortEarly: true
	};
	const fallbackRun = schema._zod.bag.fallbackRun;
	let result;
	if (fallbackRun) {
		ctx[COMPILE_FALLBACK] = true;
		result = fallbackRun({
			value,
			issues: []
		}, ctx);
	} else result = schema._zod.run({
		value,
		issues: []
	}, ctx);
	if (result instanceof Promise) throw new $ZodAsyncError();
	return result.issues.length === 0;
}
var validateAsync$1 = async (schema, value, _ctx) => {
	const ctx = _ctx ? {
		..._ctx,
		async: true,
		abortEarly: true
	} : {
		async: true,
		abortEarly: true
	};
	let result = schema._zod.run({
		value,
		issues: []
	}, ctx);
	if (result instanceof Promise) result = await result;
	return result.issues.length === 0;
};
var _encode = (_Err) => {
	const parse = _parse(_Err);
	const fn = (schema, value, _ctx, _params) => {
		const ctx = _ctx ? {
			..._ctx,
			direction: "backward"
		} : { direction: "backward" };
		return parse(schema, value, ctx, finalizeParams(fn, _params));
	};
	return fn;
};
var _decode = (_Err) => {
	const parse = _parse(_Err);
	const fn = (schema, value, _ctx, _params) => {
		return parse(schema, value, _ctx, finalizeParams(fn, _params));
	};
	return fn;
};
var _encodeAsync = (_Err) => {
	const parseAsync = _parseAsync(_Err);
	const fn = async (schema, value, _ctx, _params) => {
		const ctx = _ctx ? {
			..._ctx,
			direction: "backward"
		} : { direction: "backward" };
		return await parseAsync(schema, value, ctx, finalizeParams(fn, _params));
	};
	return fn;
};
var _decodeAsync = (_Err) => {
	const parseAsync = _parseAsync(_Err);
	const fn = async (schema, value, _ctx, _params) => {
		return await parseAsync(schema, value, _ctx, finalizeParams(fn, _params));
	};
	return fn;
};
var _safeEncode = (_Err) => (schema, value, _ctx) => {
	const ctx = _ctx ? {
		..._ctx,
		direction: "backward"
	} : { direction: "backward" };
	return _safeParse(_Err)(schema, value, ctx);
};
var _safeDecode = (_Err) => (schema, value, _ctx) => {
	return _safeParse(_Err)(schema, value, _ctx);
};
var _safeEncodeAsync = (_Err) => async (schema, value, _ctx) => {
	const ctx = _ctx ? {
		..._ctx,
		direction: "backward"
	} : { direction: "backward" };
	return _safeParseAsync(_Err)(schema, value, ctx);
};
var _safeDecodeAsync = (_Err) => async (schema, value, _ctx) => {
	return _safeParseAsync(_Err)(schema, value, _ctx);
};
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/regexes.js
/**
* @deprecated CUID v1 is deprecated by its authors due to information leakage
* (timestamps embedded in the id). Use {@link cuid2} instead.
* See https://github.com/paralleldrive/cuid.
*/
var cuid = /^[cC][0-9a-z]{6,}$/;
var cuid2 = /^[0-9a-z]+$/;
var ulid = /^[0-7][0-9A-HJKMNP-TV-Za-hjkmnp-tv-z]{25}$/;
var xid = /^[0-9a-vA-V]{20}$/;
var ksuid = /^[A-Za-z0-9]{27}$/;
var nanoid = /^[a-zA-Z0-9_-]{21}$/;
function nanoidOfLength(length) {
	return new RegExp(`^[a-zA-Z0-9_-]{${length}}$`);
}
/** ISO 8601-1 duration regex. Does not support the 8601-2 extensions like negative durations or fractional/negative components. */
var duration = /^P(?:(\d+W)|(?!.*W)(?=\d|T\d)(\d+Y)?(\d+M)?(\d+D)?(T(?=\d)(\d+H)?(\d+M)?(\d+([.,]\d+)?S)?)?)$/;
/** A regex for any UUID-like identifier: 8-4-4-4-12 hex pattern */
var guid = /^([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})$/;
/** Returns a regex for validating an RFC 9562/4122 UUID.
*
* @param version Optionally specify a version 1-8. If no version is specified, all versions are supported. */
var uuid = (version) => {
	if (!version) return /^([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[1-8][0-9a-fA-F]{3}-[89abAB][0-9a-fA-F]{3}-[0-9a-fA-F]{12}|00000000-0000-0000-0000-000000000000|ffffffff-ffff-ffff-ffff-ffffffffffff)$/;
	return new RegExp(`^([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-${version}[0-9a-fA-F]{3}-[89abAB][0-9a-fA-F]{3}-[0-9a-fA-F]{12})$`);
};
/** Practical email validation */
var email = /^(?:[A-Za-z0-9_'+\-]+\.)*[A-Za-z0-9_'+\-]*[A-Za-z0-9_+-]@(?:[A-Za-z0-9][A-Za-z0-9\-]*\.)+[A-Za-z]{2,}$/;
var _emoji$1 = `^(?=[\\s\\S]*[\\p{Extended_Pictographic}\\p{Regional_Indicator}\\u20E3])[\\p{Extended_Pictographic}\\p{Emoji_Component}]+$`;
function emoji() {
	return new RegExp(_emoji$1, "u");
}
var ipv4 = /^(?:(?:25[0-5]|2[0-4][0-9]|1[0-9][0-9]|[1-9][0-9]|[0-9])\.){3}(?:25[0-5]|2[0-4][0-9]|1[0-9][0-9]|[1-9][0-9]|[0-9])$/;
var ipv6 = /^(([0-9a-fA-F]{1,4}:){7}[0-9a-fA-F]{1,4}|([0-9a-fA-F]{1,4}:){1,7}:|([0-9a-fA-F]{1,4}:){1,6}:[0-9a-fA-F]{1,4}|([0-9a-fA-F]{1,4}:){1,5}(:[0-9a-fA-F]{1,4}){1,2}|([0-9a-fA-F]{1,4}:){1,4}(:[0-9a-fA-F]{1,4}){1,3}|([0-9a-fA-F]{1,4}:){1,3}(:[0-9a-fA-F]{1,4}){1,4}|([0-9a-fA-F]{1,4}:){1,2}(:[0-9a-fA-F]{1,4}){1,5}|[0-9a-fA-F]{1,4}:((:[0-9a-fA-F]{1,4}){1,6})|:((:[0-9a-fA-F]{1,4}){1,7}|:))$/;
var cidrv4 = /^((25[0-5]|2[0-4][0-9]|1[0-9][0-9]|[1-9][0-9]|[0-9])\.){3}(25[0-5]|2[0-4][0-9]|1[0-9][0-9]|[1-9][0-9]|[0-9])\/([0-9]|[1-2][0-9]|3[0-2])$/;
var cidrv6 = /^(([0-9a-fA-F]{1,4}:){7}[0-9a-fA-F]{1,4}|([0-9a-fA-F]{1,4}:){1,7}:|([0-9a-fA-F]{1,4}:){1,6}:[0-9a-fA-F]{1,4}|([0-9a-fA-F]{1,4}:){1,5}(:[0-9a-fA-F]{1,4}){1,2}|([0-9a-fA-F]{1,4}:){1,4}(:[0-9a-fA-F]{1,4}){1,3}|([0-9a-fA-F]{1,4}:){1,3}(:[0-9a-fA-F]{1,4}){1,4}|([0-9a-fA-F]{1,4}:){1,2}(:[0-9a-fA-F]{1,4}){1,5}|[0-9a-fA-F]{1,4}:((:[0-9a-fA-F]{1,4}){1,6})|:((:[0-9a-fA-F]{1,4}){1,7}|:))\/(12[0-8]|1[01][0-9]|[1-9]?[0-9])$/;
var base64 = /^$|^(?:[0-9a-zA-Z+/]{4})*(?:(?:[0-9a-zA-Z+/]{2}==)|(?:[0-9a-zA-Z+/]{3}=))?$/;
var base64url = /^(?:[A-Za-z0-9_-]{4})*(?:[A-Za-z0-9_-]{2,3})?$/;
var httpProtocol = /^https?$/;
var e164 = /^\+[1-9]\d{6,14}$/;
var dateSource = `(?:(?:\\d\\d[2468][048]|\\d\\d[13579][26]|\\d\\d0[48]|[02468][048]00|[13579][26]00)-02-29|\\d{4}-(?:(?:0[13578]|1[02])-(?:0[1-9]|[12]\\d|3[01])|(?:0[469]|11)-(?:0[1-9]|[12]\\d|30)|(?:02)-(?:0[1-9]|1\\d|2[0-8])))`;
/** Anchors a pattern source. The interpolation lives here rather than at the call site because
* esbuild will not drop a `@__PURE__` call whose own argument interpolates a variable, but it
* will drop `anchor(dateSource)`. Keeping it inline pinned `date` into every bundle. */
function anchor(source) {
	return new RegExp(`^${source}$`);
}
var date$1 = /*@__PURE__*/ anchor(dateSource);
function timeSource(args) {
	const hhmm = `(?:[01]\\d|2[0-3]):[0-5]\\d`;
	return typeof args.precision === "number" ? args.precision === -1 ? `${hhmm}` : args.precision === 0 ? `${hhmm}:[0-5]\\d` : `${hhmm}:[0-5]\\d\\.\\d{${args.precision}}` : args.seconds ? `${hhmm}:[0-5]\\d(?:\\.\\d+)?` : `${hhmm}(?::[0-5]\\d(?:\\.\\d+)?)?`;
}
function time(args) {
	return new RegExp(`^${timeSource(args)}$`);
}
function datetime(args) {
	const opts = ["Z"];
	if (args.offset) opts.push(`([+-](?:[01]\\d|2[0-3]):[0-5]\\d)`);
	const qualified = `${timeSource({
		precision: args.precision,
		seconds: true
	})}(?:${opts.join("|")})`;
	const timeRegex = args.local ? `${qualified}|${timeSource({ precision: args.precision })}` : qualified;
	return new RegExp(`^${dateSource}T(?:${timeRegex})$`);
}
var anyString = /^[\s\S]{0,}$/;
var integer = /^-?\d+$/;
var number$1 = /^-?\d+(?:\.\d+)?$/;
var boolean$1 = /^(?:true|false)$/i;
var _null$2 = /^null$/i;
var lowercase = /^[^A-Z]*$/;
var uppercase = /^[^a-z]*$/;
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/checks.js
var $ZodCheck = /*@__PURE__*/ $constructor("$ZodCheck", (inst, def) => {
	var _a;
	inst._zod ?? (inst._zod = {});
	inst._zod.def = def;
	(_a = inst._zod).onattach ?? (_a.onattach = []);
});
/** Default `when` for length-based checks: run only on non-nullish values with a `length`. */
var _whenHasLength = (payload) => {
	const val = payload.value;
	return !nullish(val) && val.length !== void 0;
};
var numericOriginMap = {
	number: "number",
	bigint: "bigint",
	object: "date"
};
var $ZodCheckLessThan = /*@__PURE__*/ $constructor("$ZodCheckLessThan", (inst, def) => {
	$ZodCheck.init(inst, def);
	const origin = numericOriginMap[typeof def.value];
	inst._zod.check = (payload) => {
		if (def.inclusive ? payload.value <= def.value : payload.value < def.value) return;
		payload.issues.push({
			origin: numericOriginMap[typeof payload.value] ?? origin,
			code: "too_big",
			maximum: typeof def.value === "object" ? def.value.getTime() : def.value,
			input: payload.value,
			inclusive: def.inclusive,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckGreaterThan = /*@__PURE__*/ $constructor("$ZodCheckGreaterThan", (inst, def) => {
	$ZodCheck.init(inst, def);
	const origin = numericOriginMap[typeof def.value];
	inst._zod.check = (payload) => {
		if (def.inclusive ? payload.value >= def.value : payload.value > def.value) return;
		payload.issues.push({
			origin: numericOriginMap[typeof payload.value] ?? origin,
			code: "too_small",
			minimum: typeof def.value === "object" ? def.value.getTime() : def.value,
			input: payload.value,
			inclusive: def.inclusive,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckMultipleOf = /*@__PURE__*/ $constructor("$ZodCheckMultipleOf", (inst, def) => {
	$ZodCheck.init(inst, def);
	inst._zod.check = (payload) => {
		if (typeof payload.value !== typeof def.value) throw new Error("Cannot mix number and bigint in multiple_of check.");
		if (typeof payload.value === "bigint" ? def.value !== BigInt(0) && payload.value % def.value === BigInt(0) : floatSafeRemainder(payload.value, def.value) === 0) return;
		payload.issues.push({
			origin: typeof payload.value,
			code: "not_multiple_of",
			divisor: def.value,
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckNumberFormat = /*@__PURE__*/ $constructor("$ZodCheckNumberFormat", (inst, def) => {
	$ZodCheck.init(inst, def);
	def.format = def.format || "float64";
	const isInt = def.format?.includes("int");
	const origin = isInt ? "int" : "number";
	const [minimum, maximum] = NUMBER_FORMAT_RANGES[def.format];
	inst._zod.check = (payload) => {
		const input = payload.value;
		if (isInt) {
			if (!Number.isInteger(input)) {
				payload.issues.push({
					expected: origin,
					format: def.format,
					code: "invalid_type",
					continue: false,
					input,
					inst
				});
				return;
			}
			if (!Number.isSafeInteger(input)) {
				if (input > 0) payload.issues.push({
					input,
					code: "too_big",
					maximum: Number.MAX_SAFE_INTEGER,
					note: "Integers must be within the safe integer range.",
					inst,
					origin,
					inclusive: true,
					continue: !def.abort
				});
				else payload.issues.push({
					input,
					code: "too_small",
					minimum: Number.MIN_SAFE_INTEGER,
					note: "Integers must be within the safe integer range.",
					inst,
					origin,
					inclusive: true,
					continue: !def.abort
				});
				return;
			}
		}
		if (input < minimum) payload.issues.push({
			origin: "number",
			input,
			code: "too_small",
			minimum,
			inclusive: true,
			inst,
			continue: !def.abort
		});
		if (input > maximum) payload.issues.push({
			origin: "number",
			input,
			code: "too_big",
			maximum,
			inclusive: true,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckMaxLength = /*@__PURE__*/ $constructor("$ZodCheckMaxLength", (inst, def) => {
	var _a;
	$ZodCheck.init(inst, def);
	(_a = inst._zod.def).when ?? (_a.when = _whenHasLength);
	inst._zod.check = (payload) => {
		const input = payload.value;
		const units = input.length;
		if ((typeof input === "string" && units > def.maximum ? codePointLength(input) : units) <= def.maximum) return;
		const origin = getLengthableOrigin(input);
		payload.issues.push({
			origin,
			code: "too_big",
			maximum: def.maximum,
			inclusive: true,
			input,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckMinLength = /*@__PURE__*/ $constructor("$ZodCheckMinLength", (inst, def) => {
	var _a;
	$ZodCheck.init(inst, def);
	(_a = inst._zod.def).when ?? (_a.when = _whenHasLength);
	inst._zod.check = (payload) => {
		const input = payload.value;
		const units = input.length;
		if ((typeof input === "string" && units >= def.minimum && units < def.minimum * 2 ? codePointLength(input) : units) >= def.minimum) return;
		const origin = getLengthableOrigin(input);
		payload.issues.push({
			origin,
			code: "too_small",
			minimum: def.minimum,
			inclusive: true,
			input,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckLengthEquals = /*@__PURE__*/ $constructor("$ZodCheckLengthEquals", (inst, def) => {
	var _a;
	$ZodCheck.init(inst, def);
	(_a = inst._zod.def).when ?? (_a.when = _whenHasLength);
	inst._zod.check = (payload) => {
		const input = payload.value;
		const units = input.length;
		const length = typeof input === "string" && units >= def.length && units <= def.length * 2 ? codePointLength(input) : units;
		if (length === def.length) return;
		const origin = getLengthableOrigin(input);
		const tooBig = length > def.length;
		payload.issues.push({
			origin,
			...tooBig ? {
				code: "too_big",
				maximum: def.length
			} : {
				code: "too_small",
				minimum: def.length
			},
			inclusive: true,
			exact: true,
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckStringFormat = /*@__PURE__*/ $constructor("$ZodCheckStringFormat", (inst, def) => {
	var _a, _b;
	$ZodCheck.init(inst, def);
	if (def.pattern) (_a = inst._zod).check ?? (_a.check = (payload) => {
		def.pattern.lastIndex = 0;
		if (def.pattern.test(payload.value)) return;
		payload.issues.push({
			origin: "string",
			code: "invalid_format",
			format: def.format,
			input: payload.value,
			...def.pattern ? { pattern: def.pattern.toString() } : {},
			inst,
			continue: !def.abort
		});
	});
	else (_b = inst._zod).check ?? (_b.check = () => {});
});
var $ZodCheckRegex = /*@__PURE__*/ $constructor("$ZodCheckRegex", (inst, def) => {
	$ZodCheckStringFormat.init(inst, def);
	inst._zod.check = (payload) => {
		def.pattern.lastIndex = 0;
		if (def.pattern.test(payload.value)) return;
		payload.issues.push({
			origin: "string",
			code: "invalid_format",
			format: "regex",
			input: payload.value,
			pattern: def.pattern.toString(),
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckLowerCase = /*@__PURE__*/ $constructor("$ZodCheckLowerCase", (inst, def) => {
	def.pattern ?? (def.pattern = lowercase);
	$ZodCheckStringFormat.init(inst, def);
});
var $ZodCheckUpperCase = /*@__PURE__*/ $constructor("$ZodCheckUpperCase", (inst, def) => {
	def.pattern ?? (def.pattern = uppercase);
	$ZodCheckStringFormat.init(inst, def);
});
var $ZodCheckIncludes = /*@__PURE__*/ $constructor("$ZodCheckIncludes", (inst, def) => {
	$ZodCheck.init(inst, def);
	const escapedRegex = escapeRegex(def.includes);
	def.pattern = new RegExp(typeof def.position === "number" ? `^.{${def.position},}${escapedRegex}` : escapedRegex);
	inst._zod.check = (payload) => {
		if (payload.value.includes(def.includes, def.position)) return;
		payload.issues.push({
			origin: "string",
			code: "invalid_format",
			format: "includes",
			includes: def.includes,
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckStartsWith = /*@__PURE__*/ $constructor("$ZodCheckStartsWith", (inst, def) => {
	$ZodCheck.init(inst, def);
	const pattern = new RegExp(`^${escapeRegex(def.prefix)}.*`);
	def.pattern ?? (def.pattern = pattern);
	inst._zod.check = (payload) => {
		if (payload.value.startsWith(def.prefix)) return;
		payload.issues.push({
			origin: "string",
			code: "invalid_format",
			format: "starts_with",
			prefix: def.prefix,
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckEndsWith = /*@__PURE__*/ $constructor("$ZodCheckEndsWith", (inst, def) => {
	$ZodCheck.init(inst, def);
	const pattern = new RegExp(`.*${escapeRegex(def.suffix)}$`);
	def.pattern ?? (def.pattern = pattern);
	inst._zod.check = (payload) => {
		if (payload.value.endsWith(def.suffix)) return;
		payload.issues.push({
			origin: "string",
			code: "invalid_format",
			format: "ends_with",
			suffix: def.suffix,
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCheckOverwrite = /*@__PURE__*/ $constructor("$ZodCheckOverwrite", (inst, def) => {
	$ZodCheck.init(inst, def);
	inst._zod.check = (payload) => {
		payload.value = def.tx(payload.value);
	};
});
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/doc.js
var Doc = class {
	constructor(args = [], closed = {}) {
		this.content = [];
		this.indent = 0;
		this.args = args;
		this.closed = closed;
	}
	indented(fn) {
		this.indent += 1;
		try {
			fn(this);
		} finally {
			this.indent -= 1;
		}
	}
	write(arg) {
		if (typeof arg === "function") {
			arg(this, { execution: "sync" });
			arg(this, { execution: "async" });
			return;
		}
		const lines = arg.split("\n").filter((x) => x);
		const minIndent = Math.min(...lines.map((x) => x.length - x.trimStart().length));
		const dedented = lines.map((x) => x.slice(minIndent)).map((x) => " ".repeat(this.indent * 2) + x);
		for (const line of dedented) this.content.push(line);
	}
	compile() {
		const F = Function;
		const content = this?.content ?? [``];
		return new F(...Object.keys(this.closed), `return function (${this.args.join(", ")}) {\n${content.join("\n")}\n};`)(...Object.values(this.closed));
	}
};
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/versions.js
var version = {
	major: 4,
	minor: 6,
	patch: 7
};
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/schemas.js
var $ZodType = /*@__PURE__*/ $constructor("$ZodType", (inst, def) => {
	var _a;
	inst ?? (inst = {});
	inst._zod.def = def;
	inst._zod.bag = inst._zod.bag || {};
	inst._zod.version = version;
	const defChecks = inst._zod.def.checks;
	const checks = inst._zod.traits.has("$ZodCheck") ? [inst, ...defChecks ?? []] : defChecks?.length ? [...defChecks] : [];
	for (const ch of checks) for (const fn of ch._zod.onattach) fn(inst);
	if (checks.length === 0) {
		(_a = inst._zod).deferred ?? (_a.deferred = []);
		inst._zod.deferred?.push(() => {
			inst._zod.run = inst._zod.parse;
		});
	} else {
		const runChecks = (payload, checks, ctx) => {
			if (payload.memo) return payload;
			let isAborted = aborted(payload);
			let asyncResult;
			for (const ch of checks) {
				if (ch._zod.def.when) {
					if (explicitlyAborted(payload)) continue;
					if (!ch._zod.def.when(payload)) continue;
				} else if (isAborted) continue;
				const currLen = payload.issues.length;
				const _ = ch._zod.check(payload);
				if (_ instanceof Promise && ctx?.async === false) throw new $ZodAsyncError();
				if (asyncResult || _ instanceof Promise) asyncResult = (asyncResult ?? Promise.resolve()).then(async () => {
					await _;
					if (payload.issues.length === currLen) return;
					attachSchema(payload.issues, currLen, inst);
					if (!isAborted) isAborted = aborted(payload, currLen);
				});
				else {
					if (payload.issues.length === currLen) continue;
					attachSchema(payload.issues, currLen, inst);
					if (!isAborted) isAborted = aborted(payload, currLen);
				}
			}
			if (asyncResult) return asyncResult.then(() => {
				return payload;
			});
			return payload;
		};
		const handleCanaryResult = (canary, payload, ctx) => {
			if (aborted(canary)) {
				canary.aborted = true;
				return canary;
			}
			const checkResult = runChecks(payload, checks, ctx);
			if (checkResult instanceof Promise) {
				if (ctx.async === false) throw new $ZodAsyncError();
				return checkResult.then((checkResult) => inst._zod.parse(checkResult, ctx));
			}
			return inst._zod.parse(checkResult, ctx);
		};
		inst._zod.run = (payload, ctx) => {
			if (ctx.skipChecks) return inst._zod.parse(payload, ctx);
			if (ctx.direction === "backward") {
				const canary = inst._zod.parse({
					value: payload.value,
					issues: []
				}, {
					...ctx,
					skipChecks: true
				});
				if (canary instanceof Promise) return canary.then((canary) => {
					return handleCanaryResult(canary, payload, ctx);
				});
				return handleCanaryResult(canary, payload, ctx);
			}
			const result = inst._zod.parse(payload, ctx);
			if (result instanceof Promise) {
				if (ctx.async === false) throw new $ZodAsyncError();
				return result.then((result) => runChecks(result, checks, ctx));
			}
			return runChecks(result, checks, ctx);
		};
	}
}, {
	get "~standard"() {
		return hide(this, "~standard", standardProps(this));
	},
	set "~standard"(value) {
		own(this, "~standard", value);
	}
});
/** The Standard Schema surface for `inst`. Shared so wrappers can extend it without forcing it. */
var toStandardResult = (r, ctx) => r.issues.length ? { issues: r.issues.map((iss) => finalizeIssue(iss, ctx, config())) } : { value: r.value };
async function validateAsync(inst, value) {
	const ctx = { async: true };
	return toStandardResult(await inst._zod.run({
		value,
		issues: []
	}, ctx), ctx);
}
function standardProps(inst) {
	return {
		validate: (value) => {
			const ctx = { async: false };
			try {
				const r = inst._zod.run({
					value,
					issues: []
				}, ctx);
				if (!(r instanceof Promise)) return toStandardResult(r, ctx);
			} catch (_) {}
			return validateAsync(inst, value);
		},
		vendor: "zod",
		version: 1
	};
}
var $ZodString = /*@__PURE__*/ $constructor("$ZodString", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.pattern = def.pattern ?? anyString;
	inst._zod.parse = (payload, _) => {
		if (def.coerce) try {
			payload.value = String(payload.value);
		} catch (_) {}
		if (typeof payload.value === "string") return payload;
		payload.issues.push({
			expected: "string",
			code: "invalid_type",
			input: payload.value,
			inst
		});
		return payload;
	};
});
var $ZodStringFormat = /*@__PURE__*/ $constructor("$ZodStringFormat", (inst, def) => {
	$ZodCheckStringFormat.init(inst, def);
	$ZodString.init(inst, def);
});
var $ZodGUID = /*@__PURE__*/ $constructor("$ZodGUID", (inst, def) => {
	def.pattern ?? (def.pattern = guid);
	$ZodStringFormat.init(inst, def);
});
var $ZodUUID = /*@__PURE__*/ $constructor("$ZodUUID", (inst, def) => {
	if (def.version) {
		const v = {
			v1: 1,
			v2: 2,
			v3: 3,
			v4: 4,
			v5: 5,
			v6: 6,
			v7: 7,
			v8: 8
		}[def.version];
		if (v === void 0) throw new Error(`Invalid UUID version: "${def.version}"`);
		def.pattern ?? (def.pattern = uuid(v));
	} else def.pattern ?? (def.pattern = uuid());
	$ZodStringFormat.init(inst, def);
});
var $ZodEmail = /*@__PURE__*/ $constructor("$ZodEmail", (inst, def) => {
	def.pattern ?? (def.pattern = email);
	$ZodStringFormat.init(inst, def);
});
function canParseURL(input) {
	try {
		if (typeof URL !== "undefined" && typeof URL.canParse === "function") return URL.canParse(input);
		new URL(input);
		return true;
	} catch {
		return false;
	}
}
function validateURL(trimmed, def) {
	if (!("normalize" in def) && !("hostname" in def) && !("protocol" in def)) return canParseURL(trimmed) || 2;
	return parseURLObject(trimmed, def);
}
/** Parses a URL while preserving the non-normalizing HTTP guard. */
function parseURLObject(trimmed, def) {
	if (!def.normalize && def.protocol?.source === httpProtocol.source && !/^https?:\/\//i.test(trimmed)) return 1;
	try {
		if (typeof URL !== "undefined") {
			const URLStatic = URL;
			if (typeof URLStatic.parse === "function") return URLStatic.parse(trimmed) ?? 2;
		}
		return new URL(trimmed);
	} catch {
		return 2;
	}
}
var asciiTabOrNewline = /[\t\n\r]/g;
/** The URL parser deletes every ASCII tab, LF and CR from its input before it parses, so `new URL("https://exa\nmple.com")` reports on `example.com`. Applying the same deletion to the returned value closes the half of that divergence which can move the host; the parser's other rewrite, stripping C0 controls at the edges, cannot. */
function stripTabAndNewline(value) {
	return value.replace(asciiTabOrNewline, "");
}
function urlHostnameOk(url, hostname) {
	hostname.lastIndex = 0;
	return hostname.test(url.hostname);
}
function urlProtocolOk(url, protocol) {
	protocol.lastIndex = 0;
	return protocol.test(url.protocol.endsWith(":") ? url.protocol.slice(0, -1) : url.protocol);
}
var $ZodURL = /*@__PURE__*/ $constructor("$ZodURL", (inst, def) => {
	$ZodStringFormat.init(inst, def);
	inst._zod.check = (payload) => {
		try {
			const trimmed = payload.value.trim();
			const url = validateURL(trimmed, def);
			if (url === 1) {
				payload.issues.push({
					code: "invalid_format",
					format: "url",
					note: "Invalid URL format",
					input: payload.value,
					inst,
					continue: !def.abort
				});
				return;
			}
			if (url === 2) {
				payload.issues.push({
					code: "invalid_format",
					format: "url",
					input: payload.value,
					inst,
					continue: !def.abort
				});
				return;
			}
			if (url === true) {
				payload.value = stripTabAndNewline(trimmed);
				return;
			}
			if (def.hostname && !urlHostnameOk(url, def.hostname)) payload.issues.push({
				code: "invalid_format",
				format: "url",
				note: "Invalid hostname",
				pattern: def.hostname.source,
				input: payload.value,
				inst,
				continue: !def.abort
			});
			if (def.protocol && !urlProtocolOk(url, def.protocol)) payload.issues.push({
				code: "invalid_format",
				format: "url",
				note: "Invalid protocol",
				pattern: def.protocol.source,
				input: payload.value,
				inst,
				continue: !def.abort
			});
			payload.value = def.normalize ? url.href : stripTabAndNewline(trimmed);
			return;
		} catch (_) {
			payload.issues.push({
				code: "invalid_format",
				format: "url",
				input: payload.value,
				inst,
				continue: !def.abort
			});
		}
	};
});
var $ZodEmoji = /*@__PURE__*/ $constructor("$ZodEmoji", (inst, def) => {
	def.pattern ?? (def.pattern = emoji());
	$ZodStringFormat.init(inst, def);
});
var $ZodNanoID = /*@__PURE__*/ $constructor("$ZodNanoID", (inst, def) => {
	if (def.length !== void 0 && (!Number.isInteger(def.length) || def.length < 1)) throw new Error(`Invalid nanoid length: ${def.length}`);
	def.pattern ?? (def.pattern = def.length === void 0 ? nanoid : nanoidOfLength(def.length));
	$ZodStringFormat.init(inst, def);
});
/**
* @deprecated CUID v1 is deprecated by its authors due to information leakage
* (timestamps embedded in the id). Use {@link $ZodCUID2} instead.
* See https://github.com/paralleldrive/cuid.
*/
var $ZodCUID = /*@__PURE__*/ $constructor("$ZodCUID", (inst, def) => {
	def.pattern ?? (def.pattern = cuid);
	$ZodStringFormat.init(inst, def);
});
var $ZodCUID2 = /*@__PURE__*/ $constructor("$ZodCUID2", (inst, def) => {
	def.pattern ?? (def.pattern = cuid2);
	$ZodStringFormat.init(inst, def);
});
var $ZodULID = /*@__PURE__*/ $constructor("$ZodULID", (inst, def) => {
	def.pattern ?? (def.pattern = ulid);
	$ZodStringFormat.init(inst, def);
});
var $ZodXID = /*@__PURE__*/ $constructor("$ZodXID", (inst, def) => {
	def.pattern ?? (def.pattern = xid);
	$ZodStringFormat.init(inst, def);
});
var $ZodKSUID = /*@__PURE__*/ $constructor("$ZodKSUID", (inst, def) => {
	def.pattern ?? (def.pattern = ksuid);
	$ZodStringFormat.init(inst, def);
});
var $ZodISODateTime = /*@__PURE__*/ $constructor("$ZodISODateTime", (inst, def) => {
	def.pattern ?? (def.pattern = datetime(def));
	$ZodStringFormat.init(inst, def);
});
var $ZodISODate = /*@__PURE__*/ $constructor("$ZodISODate", (inst, def) => {
	def.pattern ?? (def.pattern = date$1);
	$ZodStringFormat.init(inst, def);
});
var $ZodISOTime = /*@__PURE__*/ $constructor("$ZodISOTime", (inst, def) => {
	def.pattern ?? (def.pattern = time(def));
	$ZodStringFormat.init(inst, def);
});
var $ZodISODuration = /*@__PURE__*/ $constructor("$ZodISODuration", (inst, def) => {
	def.pattern ?? (def.pattern = duration);
	$ZodStringFormat.init(inst, def);
});
var $ZodIPv4 = /*@__PURE__*/ $constructor("$ZodIPv4", (inst, def) => {
	def.pattern ?? (def.pattern = ipv4);
	$ZodStringFormat.init(inst, def);
});
/** An IPv6 address is written with hex digits, colons and dots, and nothing else. The guard is what makes the check below an IPv6 check: `new URL("http://[...]")` parses an authority, not an address, so `@` and `\` re-delimit it and `"::@1\\"` validates against the host `0.0.0.1`. The URL parser also deletes ASCII tab, LF and CR rather than failing, which is how `"::1\n"` validated as `::1`. */
var ipv6Alphabet = /^[0-9a-fA-F:.]+$/;
function isValidIPv6(value) {
	if (!ipv6Alphabet.test(value)) return false;
	return canParseURL(`http://[${value}]`);
}
var $ZodIPv6 = /*@__PURE__*/ $constructor("$ZodIPv6", (inst, def) => {
	def.pattern ?? (def.pattern = ipv6);
	$ZodStringFormat.init(inst, def);
	inst._zod.check = (payload) => {
		if (!isValidIPv6(payload.value)) payload.issues.push({
			code: "invalid_format",
			format: "ipv6",
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodCIDRv4 = /*@__PURE__*/ $constructor("$ZodCIDRv4", (inst, def) => {
	def.pattern ?? (def.pattern = cidrv4);
	$ZodStringFormat.init(inst, def);
});
function isValidCIDRv6(value) {
	const parts = value.split("/");
	if (parts.length !== 2) return false;
	const [address, prefix] = parts;
	if (!prefix) return false;
	const prefixNum = Number(prefix);
	if (`${prefixNum}` !== prefix) return false;
	if (prefixNum < 0 || prefixNum > 128) return false;
	return isValidIPv6(address);
}
var $ZodCIDRv6 = /*@__PURE__*/ $constructor("$ZodCIDRv6", (inst, def) => {
	def.pattern ?? (def.pattern = cidrv6);
	$ZodStringFormat.init(inst, def);
	inst._zod.check = (payload) => {
		if (!isValidCIDRv6(payload.value)) payload.issues.push({
			code: "invalid_format",
			format: "cidrv6",
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
function isValidBase64(data) {
	if (data === "") return true;
	if (/\s/.test(data)) return false;
	if (data.length % 4 !== 0) return false;
	try {
		atob(data);
		return true;
	} catch {
		return false;
	}
}
var base64Charset = /^[0-9a-zA-Z+/]*={0,2}$/;
var $ZodBase64 = /*@__PURE__*/ $constructor("$ZodBase64", (inst, def) => {
	def.pattern ?? (def.pattern = base64Charset);
	$ZodStringFormat.init(inst, def);
	inst._zod.check = (payload) => {
		if (isValidBase64(payload.value)) return;
		payload.issues.push({
			code: "invalid_format",
			format: "base64",
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var base64urlCharset = /^[A-Za-z0-9_-]*$/;
function isValidBase64URL(data) {
	if (!base64urlCharset.test(data)) return false;
	const base64 = data.replace(/[-_]/g, (c) => c === "-" ? "+" : "/");
	return isValidBase64(base64.padEnd(Math.ceil(base64.length / 4) * 4, "="));
}
var $ZodBase64URL = /*@__PURE__*/ $constructor("$ZodBase64URL", (inst, def) => {
	def.pattern ?? (def.pattern = base64urlCharset);
	$ZodStringFormat.init(inst, def);
	inst._zod.check = (payload) => {
		if (isValidBase64URL(payload.value)) return;
		payload.issues.push({
			code: "invalid_format",
			format: "base64url",
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodE164 = /*@__PURE__*/ $constructor("$ZodE164", (inst, def) => {
	def.pattern ?? (def.pattern = e164);
	$ZodStringFormat.init(inst, def);
});
function isValidJWT(token, algorithm = null) {
	try {
		const tokensParts = token.split(".");
		if (tokensParts.length !== 3) return false;
		const [header] = tokensParts;
		if (!header) return false;
		const parsedHeader = JSON.parse(atob(header));
		if ("typ" in parsedHeader && parsedHeader?.typ !== "JWT") return false;
		if (!parsedHeader.alg) return false;
		if (algorithm && (!("alg" in parsedHeader) || parsedHeader.alg !== algorithm)) return false;
		return true;
	} catch {
		return false;
	}
}
var $ZodJWT = /*@__PURE__*/ $constructor("$ZodJWT", (inst, def) => {
	$ZodStringFormat.init(inst, def);
	inst._zod.check = (payload) => {
		if (isValidJWT(payload.value, def.alg)) return;
		payload.issues.push({
			code: "invalid_format",
			format: "jwt",
			input: payload.value,
			inst,
			continue: !def.abort
		});
	};
});
var $ZodNumber = /*@__PURE__*/ $constructor("$ZodNumber", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.pattern = number$1;
	inst._zod.parse = (payload, _ctx) => {
		if (def.coerce) try {
			payload.value = Number(payload.value);
		} catch (_) {}
		const input = payload.value;
		if (typeof input === "number" && !Number.isNaN(input) && Number.isFinite(input)) return payload;
		const received = typeof input === "number" ? Number.isNaN(input) ? "NaN" : !Number.isFinite(input) ? String(input) : void 0 : void 0;
		payload.issues.push({
			expected: "number",
			code: "invalid_type",
			input,
			inst,
			...received ? { received } : {}
		});
		return payload;
	};
});
var $ZodNumberFormat = /*@__PURE__*/ $constructor("$ZodNumberFormat", (inst, def) => {
	$ZodCheckNumberFormat.init(inst, def);
	$ZodNumber.init(inst, def);
});
var $ZodBoolean = /*@__PURE__*/ $constructor("$ZodBoolean", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.pattern = boolean$1;
	inst._zod.parse = (payload, _ctx) => {
		if (def.coerce) try {
			payload.value = Boolean(payload.value);
		} catch (_) {}
		const input = payload.value;
		if (typeof input === "boolean") return payload;
		payload.issues.push({
			expected: "boolean",
			code: "invalid_type",
			input,
			inst
		});
		return payload;
	};
});
var $ZodNull = /*@__PURE__*/ $constructor("$ZodNull", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.pattern = _null$2;
	inst._zod.values = /* @__PURE__ */ new Set([null]);
	inst._zod.parse = (payload, _ctx) => {
		const input = payload.value;
		if (input === null) return payload;
		payload.issues.push({
			expected: "null",
			code: "invalid_type",
			input,
			inst
		});
		return payload;
	};
});
var $ZodUnknown = /*@__PURE__*/ $constructor("$ZodUnknown", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.parse = (payload) => payload;
});
var $ZodNever = /*@__PURE__*/ $constructor("$ZodNever", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.parse = (payload, _ctx) => {
		payload.issues.push({
			expected: "never",
			code: "invalid_type",
			input: payload.value,
			inst
		});
		return payload;
	};
});
function capSize(inst, size) {
	const caps = sizeCaps(inst._zod.def.checks);
	if (!caps.length) return;
	const cap = Math.min(...caps.map((c) => c[0]));
	const parse = inst._zod.parse;
	inst._zod.parse = (payload, ctx) => {
		const n = size(payload.value);
		if (n > cap && !ctx?.skipChecks && ctx?.direction !== "backward") {
			for (const [max, ch] of sizeCaps(inst._zod.def.checks)) if (n > max && ch._zod.def.when(payload)) {
				const start = payload.issues.length;
				ch._zod.check(payload);
				payload.issues[start].continue = false;
				attachSchema(payload.issues, start, inst);
				return payload;
			}
		}
		return parse(payload, ctx);
	};
}
var arraySize = (input) => Array.isArray(input) ? input.length : -1;
function handleArrayResult(result, final, index) {
	if (result.issues.length) final.issues.push(...prefixIssues(index, result.issues));
	final.value[index] = result.value;
}
var $ZodArray = /*@__PURE__*/ $constructor("$ZodArray", (inst, def) => {
	$ZodType.init(inst, def);
	const memo = globalConfig.memoizer;
	memo?.attach(inst);
	inst._zod.parse = (payload, ctx) => {
		const input = payload.value;
		if (!Array.isArray(input)) {
			payload.issues.push({
				expected: "array",
				code: "invalid_type",
				input,
				inst
			});
			return payload;
		}
		payload.value = memo ? memo.alloc(inst, payload, Array(input.length), ctx) : Array(input.length);
		const proms = [];
		const abortEarly = ctx?.abortEarly;
		for (let i = 0; i < input.length; i++) {
			const item = input[i];
			const result = def.element._zod.run({
				value: item,
				issues: []
			}, ctx);
			if (result instanceof Promise) proms.push(result.then((result) => handleArrayResult(result, payload, i)));
			else {
				handleArrayResult(result, payload, i);
				if (abortEarly && result.issues.length !== 0 && aborted(result)) break;
			}
		}
		if (proms.length) return Promise.all(proms).then(() => payload);
		return payload;
	};
	capSize(inst, arraySize);
});
function handlePropertyResult(result, final, key, input, optin, optout) {
	const isPresent = key in input;
	const isOptionalOut = optout === "optional";
	if (!isPresent && isOptionalOut && optin === "optional") return;
	if (result.issues.length) {
		if (optin !== void 0 && isOptionalOut && !isPresent) return;
		final.issues.push(...prefixIssues(key, result.issues));
	}
	if (!isPresent && optin === void 0) {
		if (!result.issues.length) final.issues.push({
			code: "invalid_type",
			expected: "nonoptional",
			input: void 0,
			path: [key]
		});
		return;
	}
	if (result.value === void 0) {
		if (isPresent || optin === "defaulted" && !isOptionalOut) final.value[key] = void 0;
	} else final.value[key] = result.value;
}
var NO_SYMBOL_KEYS = [];
function normalizeDef(def) {
	const keys = Object.keys(def.shape);
	const ownSymbols = Object.getOwnPropertySymbols(def.shape);
	const symbolKeys = ownSymbols.length ? ownSymbols : NO_SYMBOL_KEYS;
	const allKeys = symbolKeys.length ? [...keys, ...symbolKeys] : keys;
	for (const k of allKeys) if (!def.shape?.[k]?._zod?.traits?.has("$ZodType")) throw new Error(`Invalid element at key "${String(k)}": expected a Zod schema`);
	const okeys = optionalKeys(def.shape);
	return {
		...def,
		allKeys,
		symbolKeys,
		keySet: new Set(keys),
		numKeys: keys.length,
		optionalKeys: new Set(okeys)
	};
}
function handleCatchall(proms, input, payload, ctx, def, inst, abortEarly) {
	const unrecognized = [];
	const keySet = def.keySet;
	const _catchall = def.catchall._zod;
	const t = _catchall.def.type;
	const optin = _catchall.optin;
	const optout = _catchall.optout;
	let seen = 0;
	for (const key in input) {
		if (abortEarly && payload.issues.length !== seen) {
			if (aborted(payload, seen)) break;
			seen = payload.issues.length;
		}
		if (keySet.has(key)) continue;
		if (key === "__proto__") {
			if (t === "never") unrecognized.push(key);
			continue;
		}
		if (t === "never") {
			unrecognized.push(key);
			continue;
		}
		const r = _catchall.run({
			value: input[key],
			issues: []
		}, ctx);
		if (r instanceof Promise) proms.push(r.then((r) => handlePropertyResult(r, payload, key, input, optin, optout)));
		else handlePropertyResult(r, payload, key, input, optin, optout);
	}
	if (unrecognized.length) payload.issues.push({
		code: "unrecognized_keys",
		keys: unrecognized,
		input,
		inst,
		continue: true
	});
	if (!proms.length) return payload;
	return Promise.all(proms).then(() => {
		return payload;
	});
}
var $ZodObject = /*@__PURE__*/ $constructor("$ZodObject", (inst, def) => {
	$ZodType.init(inst, def);
	const desc = Object.getOwnPropertyDescriptor(def, "shape");
	const sh = desc?.get ? desc.get.raw : def.shape ?? {};
	if (sh) {
		const get = () => {
			const newSh = { ...sh };
			Object.defineProperty(def, "shape", { value: newSh });
			get.raw = newSh;
			return newSh;
		};
		get.raw = sh;
		Object.defineProperty(def, "shape", { get });
	}
	const _normalized = cached(() => normalizeDef(def));
	defineLazyInternal(inst, "propValues", (zod) => {
		const shape = zod.def.shape;
		const propValues = {};
		for (const key in shape) {
			const field = shape[key]._zod;
			if (field.values) {
				if (!Object.prototype.hasOwnProperty.call(propValues, key)) assignProp(propValues, key, /* @__PURE__ */ new Set());
				for (const v of field.values) propValues[key].add(v);
				if (field.optin !== void 0) propValues[key].add(void 0);
			}
		}
		return propValues;
	});
	const isObject$1 = isObject;
	const catchall = def.catchall;
	let value;
	const memo = globalConfig.memoizer;
	memo?.attach(inst);
	inst._zod.parse = (payload, ctx) => {
		value ?? (value = _normalized.value);
		const input = payload.value;
		if (!isObject$1(input)) {
			payload.issues.push({
				expected: "object",
				code: "invalid_type",
				input,
				inst
			});
			return payload;
		}
		payload.value = memo ? memo.alloc(inst, payload, {}, ctx) : {};
		const proms = [];
		const shape = value.shape;
		const abortEarly = ctx?.abortEarly;
		let seen = payload.issues.length;
		for (const key of value.allKeys) {
			if (abortEarly && payload.issues.length !== seen) {
				if (aborted(payload, seen)) break;
				seen = payload.issues.length;
			}
			if (key === "__proto__") continue;
			const el = shape[key];
			const optin = el._zod.optin;
			const optout = el._zod.optout;
			const r = el._zod.run({
				value: input[key],
				issues: []
			}, ctx);
			if (r instanceof Promise) proms.push(r.then((r) => handlePropertyResult(r, payload, key, input, optin, optout)));
			else handlePropertyResult(r, payload, key, input, optin, optout);
		}
		if (!catchall) return proms.length ? Promise.all(proms).then(() => payload) : payload;
		return handleCatchall(proms, input, payload, ctx, _normalized.value, inst, abortEarly === true);
	};
});
var $ZodObjectJIT = /*@__PURE__*/ $constructor("$ZodObjectJIT", (inst, def) => {
	$ZodObject.init(inst, def);
	const superParse = inst._zod.parse;
	const _normalized = cached(() => normalizeDef(def));
	const memo = globalConfig.memoizer;
	const generateFastpass = (shape) => {
		const normalized = _normalized.value;
		const syms = normalized.symbolKeys;
		const doc = new Doc(["payload", "ctx"], {
			shape,
			inst,
			memo,
			syms
		});
		const parseStr = (k) => `shape[${k}]._zod.run({ value: input[${k}], issues: [] }, ctx)`;
		const prefixStr = (id, k) => `
          let ${id}_ab = false;
          for (let i = 0; i < ${id}.issues.length; i++) {
            const iss = ${id}.issues[i];
            iss.path = iss.path ? [${k}, ...iss.path] : [${k}];
            payload.issues.push(iss);
            if (iss.continue !== true) ${id}_ab = true;
          }
          if (${id}_ab && ctx && ctx.abortEarly) {
            payload.value = newResult;
            return payload;
          }`;
		doc.write(`const input = payload.value;`);
		const ids = Object.create(null);
		let counter = 0;
		for (const key of normalized.allKeys) ids[key] = `key_${counter++}`;
		doc.write(memo ? `const newResult = memo.alloc(inst, payload, {}, ctx);` : `const newResult = {};`);
		for (const key of normalized.allKeys) {
			if (key === "__proto__") continue;
			const id = ids[key];
			const k = typeof key === "symbol" ? `syms[${syms.indexOf(key)}]` : esc(key);
			const isPresent = `${k} in input`;
			const schema = shape[key];
			const optin = schema?._zod?.optin;
			const isOptionalIn = optin !== void 0;
			const isOptionalOut = schema?._zod?.optout === "optional";
			doc.write(`const ${id} = ${parseStr(k)};`);
			if (isOptionalIn && isOptionalOut) {
				const assign = optin === "optional" ? `${id}_present` : `${id}.value !== undefined || ${id}_present`;
				doc.write(`
        const ${id}_present = ${isPresent};
        if (!${id}.issues.length || ${id}_present) {
          if (${id}.issues.length) {${prefixStr(id, k)}
          }

          if (${assign}) {
            newResult[${k}] = ${id}.value;
          }
        }

      `);
			} else if (!isOptionalIn) doc.write(`
        const ${id}_present = ${isPresent};
        if (${id}.issues.length) {${prefixStr(id, k)}
        }
        if (!${id}_present && !${id}.issues.length) {
          payload.issues.push({
            code: "invalid_type",
            expected: "nonoptional",
            input: undefined,
            path: [${k}]
          });
          if (ctx && ctx.abortEarly) {
            payload.value = newResult;
            return payload;
          }
        }

        if (${id}_present) {
          newResult[${k}] = ${id}.value;
        }

      `);
			else {
				doc.write(`
        if (${id}.issues.length) {${prefixStr(id, k)}
        }
      `);
				if (optin === "defaulted") doc.write(`newResult[${k}] = ${id}.value;`);
				else doc.write(`
        if (${id}.value !== undefined || ${isPresent}) {
          newResult[${k}] = ${id}.value;
        }
      `);
			}
		}
		doc.write(`payload.value = newResult;`);
		doc.write(`return payload;`);
		return doc.compile();
	};
	let fastpass;
	const isObject$2 = isObject;
	const jit = !globalConfig.jitless;
	const fastEnabled = jit && allowsEval.value;
	const catchall = def.catchall;
	let value;
	inst._zod.parse = (payload, ctx) => {
		value ?? (value = _normalized.value);
		const input = payload.value;
		if (!isObject$2(input)) {
			payload.issues.push({
				expected: "object",
				code: "invalid_type",
				input,
				inst
			});
			return payload;
		}
		if (jit && fastEnabled && ctx?.async === false && ctx.jitless !== true) {
			if (!fastpass) fastpass = generateFastpass(def.shape);
			payload = fastpass(payload, ctx);
			if (!catchall) return payload;
			return handleCatchall([], input, payload, ctx, value, inst, ctx?.abortEarly === true);
		}
		return superParse(payload, ctx);
	};
});
function handleUnionResults(results, final, inst, ctx) {
	for (const result of results) if (result.issues.length === 0) {
		final.value = result.value;
		return final;
	}
	const nonaborted = results.filter((r) => !aborted(r));
	if (nonaborted.length === 1) {
		final.value = nonaborted[0].value;
		return nonaborted[0];
	}
	final.issues.push({
		code: "invalid_union",
		input: final.value,
		inst,
		errors: results.map((result) => result.issues.map((iss) => finalizeIssue(iss, ctx, config())))
	});
	return final;
}
var $ZodUnion = /*@__PURE__*/ $constructor("$ZodUnion", (inst, def) => {
	$ZodType.init(inst, def);
	defineLazyInternal(inst, "optin", (zod) => zod.def.options.some((o) => o._zod.optin === "defaulted") ? "defaulted" : zod.def.options.some((o) => o._zod.optin !== void 0) ? "optional" : void 0);
	defineLazyInternal(inst, "optout", (zod) => zod.def.options.some((o) => o._zod.optout === "optional") ? "optional" : void 0);
	defineLazyInternal(inst, "values", (zod) => {
		if (zod.def.options.every((o) => o._zod.values)) return new Set(zod.def.options.flatMap((option) => Array.from(option._zod.values)));
	});
	defineLazyInternal(inst, "pattern", (zod) => {
		if (zod.def.options.every((o) => o._zod.pattern)) {
			const patterns = zod.def.options.map((o) => o._zod.pattern);
			return new RegExp(`^(${patterns.map((p) => cleanRegex(p.source)).join("|")})$`);
		}
	});
	const first = def.options.length === 1 ? def.options[0]._zod.run : null;
	inst._zod.parse = (payload, ctx) => {
		if (first) return first(payload, ctx);
		let async = false;
		const results = [];
		for (const option of def.options) {
			const result = option._zod.run({
				value: payload.value,
				issues: []
			}, ctx);
			if (result instanceof Promise) {
				results.push(result);
				async = true;
			} else {
				if (result.issues.length === 0) return result;
				results.push(result);
			}
		}
		if (!async) return handleUnionResults(results, payload, inst, ctx);
		return Promise.all(results).then((results) => {
			return handleUnionResults(results, payload, inst, ctx);
		});
	};
});
function discriminatorMap(def) {
	const map = /* @__PURE__ */ new Map();
	for (const option of def.options) {
		const values = option._zod.propValues?.[def.discriminator];
		if (!values || values.size === 0) throw new Error(`Invalid discriminated union option at index "${def.options.indexOf(option)}"`);
		for (const value of values) if (map.has(value)) {
			if (value !== void 0) throw new Error(`Duplicate discriminator value "${String(value)}"`);
			map.set(value, null);
		} else map.set(value, option);
	}
	return map;
}
var $ZodDiscriminatedUnion = /*@__PURE__*/ $constructor("$ZodDiscriminatedUnion", (inst, def) => {
	def.inclusive = false;
	$ZodUnion.init(inst, def);
	const _super = inst._zod.parse;
	defineLazyInternal(inst, "propValues", (zod) => {
		const propValues = {};
		let undefinedCount = 0;
		for (const option of zod.def.options) {
			const pv = option._zod.propValues;
			if (!pv || Object.keys(pv).length === 0) throw new Error(`Invalid discriminated union option at index "${zod.def.options.indexOf(option)}"`);
			if (pv[zod.def.discriminator]?.has(void 0)) undefinedCount++;
			for (const [k, v] of Object.entries(pv)) {
				if (!Object.prototype.hasOwnProperty.call(propValues, k)) assignProp(propValues, k, /* @__PURE__ */ new Set());
				for (const val of v) propValues[k].add(val);
			}
		}
		if (!zod.def.unionFallback && undefinedCount > 1) propValues[zod.def.discriminator]?.delete(void 0);
		return propValues;
	});
	def.options.forEach((option, i) => {
		const propShape = rawShape(option._zod.def);
		if (propShape && !Object.prototype.hasOwnProperty.call(propShape, def.discriminator)) throw new Error(`Invalid discriminated union option at index "${i}"`);
	});
	const disc = cached(() => discriminatorMap(def));
	inst._zod.parse = (payload, ctx) => {
		const input = payload.value;
		if (!isObject(input)) {
			payload.issues.push({
				code: "invalid_type",
				expected: "object",
				input,
				inst
			});
			return payload;
		}
		const value = input?.[def.discriminator];
		const opt = disc.value.get(value);
		if (opt && (value !== void 0 || ctx.direction !== "backward")) return opt._zod.run(payload, ctx);
		if (def.unionFallback || ctx.direction === "backward") return _super(payload, ctx);
		payload.issues.push({
			code: "invalid_union",
			errors: [],
			note: "No matching discriminator",
			discriminator: def.discriminator,
			options: Array.from(disc.value.keys()).filter((value) => disc.value.get(value) !== null),
			input,
			path: [def.discriminator],
			inst
		});
		return payload;
	};
});
var $ZodIntersection = /*@__PURE__*/ $constructor("$ZodIntersection", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.parse = (payload, ctx) => {
		const input = payload.value;
		const left = def.left._zod.run({
			value: input,
			issues: []
		}, ctx);
		const right = def.right._zod.run({
			value: input,
			issues: []
		}, ctx);
		if (left instanceof Promise || right instanceof Promise) return Promise.all([left, right]).then(([left, right]) => {
			return handleIntersectionResults(payload, left, right);
		});
		return handleIntersectionResults(payload, left, right);
	};
});
function mergeValues(a, b) {
	if (a === b) return {
		valid: true,
		data: a
	};
	if (a instanceof Date && b instanceof Date && +a === +b) return {
		valid: true,
		data: a
	};
	if (isPlainObject(a) && isPlainObject(b)) {
		const bKeys = Object.keys(b);
		const sharedKeys = Object.keys(a).filter((key) => bKeys.indexOf(key) !== -1);
		const newObj = {
			...a,
			...b
		};
		if (Object.prototype.hasOwnProperty.call(newObj, "__proto__")) delete newObj.__proto__;
		for (const key of sharedKeys) {
			if (key === "__proto__") continue;
			const sharedValue = mergeValues(a[key], b[key]);
			if (!sharedValue.valid) return {
				valid: false,
				mergeErrorPath: [key, ...sharedValue.mergeErrorPath]
			};
			newObj[key] = sharedValue.data;
		}
		return {
			valid: true,
			data: newObj
		};
	}
	if (Array.isArray(a) && Array.isArray(b)) {
		if (a.length !== b.length) return {
			valid: false,
			mergeErrorPath: []
		};
		const newArray = [];
		for (let index = 0; index < a.length; index++) {
			const sharedValue = mergeValues(a[index], b[index]);
			if (!sharedValue.valid) return {
				valid: false,
				mergeErrorPath: [index, ...sharedValue.mergeErrorPath]
			};
			newArray.push(sharedValue.data);
		}
		return {
			valid: true,
			data: newArray
		};
	}
	return {
		valid: false,
		mergeErrorPath: []
	};
}
function handleIntersectionResults(result, left, right) {
	const unrecKeys = /* @__PURE__ */ new Map();
	let unrecIssue;
	const keyIssues = /* @__PURE__ */ new Map();
	const collect = (iss, side) => {
		let keys;
		if (iss.code === "unrecognized_keys" && !iss.path?.length) {
			unrecIssue ?? (unrecIssue = iss);
			keys = iss.keys;
		} else if (iss.code === "invalid_key" && iss.origin === "record" && iss.path?.length === 1) {
			const k = String(iss.path[0]);
			if (!keyIssues.has(k)) keyIssues.set(k, iss);
			keys = [k];
		} else return false;
		for (const k of keys) {
			if (!unrecKeys.has(k)) unrecKeys.set(k, {});
			unrecKeys.get(k)[side] = true;
		}
		return true;
	};
	for (const iss of left.issues) if (!collect(iss, "l")) result.issues.push(iss);
	for (const iss of right.issues) if (!collect(iss, "r")) result.issues.push(iss);
	const bothKeys = [...unrecKeys].filter(([, f]) => f.l && f.r).map(([k]) => k);
	if (bothKeys.length) {
		const aggregated = unrecIssue ? bothKeys.filter((k) => unrecIssue.keys.includes(k)) : [];
		if (aggregated.length) result.issues.push({
			...unrecIssue,
			keys: aggregated
		});
		for (const k of bothKeys) if (!aggregated.includes(k) && keyIssues.has(k)) result.issues.push(keyIssues.get(k));
	}
	const merged = mergeValues(left.value, right.value);
	if (!merged.valid) {
		if (aborted(result)) return result;
		throw new Error(`Unmergable intersection. Error path: ${JSON.stringify(merged.mergeErrorPath)}`);
	}
	result.value = merged.data;
	return result;
}
var $ZodTuple = /*@__PURE__*/ $constructor("$ZodTuple", (inst, def) => {
	$ZodType.init(inst, def);
	const items = def.items;
	const memo = globalConfig.memoizer;
	memo?.attach(inst);
	inst._zod.parse = (payload, ctx) => {
		const input = payload.value;
		if (!Array.isArray(input)) {
			payload.issues.push({
				input,
				inst,
				expected: "tuple",
				code: "invalid_type"
			});
			return payload;
		}
		payload.value = memo ? memo.alloc(inst, payload, [], ctx) : [];
		const proms = [];
		const optinStart = getTupleOptStart(items, "optin");
		const optoutStart = getTupleOptStart(items, "optout");
		if (!def.rest) {
			if (input.length < optinStart) {
				payload.issues.push({
					code: "too_small",
					minimum: optinStart,
					inclusive: true,
					input,
					inst,
					origin: "array"
				});
				return payload;
			}
			if (input.length > items.length) payload.issues.push({
				code: "too_big",
				maximum: items.length,
				inclusive: true,
				input,
				inst,
				origin: "array"
			});
		}
		const itemResults = new Array(items.length);
		const abortEarly = def.rest ? ctx?.abortEarly : void 0;
		let itemAborted = false;
		for (let i = 0; i < items.length; i++) {
			const r = items[i]._zod.run({
				value: input[i],
				issues: []
			}, ctx);
			if (r instanceof Promise) proms.push(r.then((rr) => {
				itemResults[i] = rr;
			}));
			else {
				itemResults[i] = r;
				if (abortEarly && !itemAborted && r.issues.length) itemAborted = aborted(r);
			}
		}
		if (def.rest && !itemAborted) {
			let i = items.length - 1;
			const rest = input.slice(items.length);
			let seen = payload.issues.length;
			for (const el of rest) {
				if (abortEarly && payload.issues.length !== seen) {
					if (aborted(payload, seen)) break;
					seen = payload.issues.length;
				}
				i++;
				const result = def.rest._zod.run({
					value: el,
					issues: []
				}, ctx);
				if (result instanceof Promise) proms.push(result.then((r) => handleTupleResult(r, payload, i)));
				else handleTupleResult(result, payload, i);
			}
		}
		if (proms.length) return Promise.all(proms).then(() => handleTupleResults(itemResults, payload, items, input, optoutStart));
		return handleTupleResults(itemResults, payload, items, input, optoutStart);
	};
});
function getTupleOptStart(items, key) {
	for (let i = items.length - 1; i >= 0; i--) if (!(key === "optin" ? items[i]._zod.optin !== void 0 : items[i]._zod.optout === "optional")) return i + 1;
	return 0;
}
function handleTupleResult(result, final, index) {
	if (result.issues.length) final.issues.push(...prefixIssues(index, result.issues));
	final.value[index] = result.value;
}
function handleTupleResults(itemResults, final, items, input, optoutStart) {
	for (let i = 0; i < items.length; i++) {
		const r = itemResults[i];
		const isPresent = i < input.length;
		if (!isPresent && i >= optoutStart && items[i]._zod.optin === "optional") {
			final.value.length = i;
			break;
		}
		if (r.issues.length) {
			if (!isPresent && i >= optoutStart) {
				final.value.length = i;
				break;
			}
			final.issues.push(...prefixIssues(i, r.issues));
		}
		final.value[i] = r.value;
	}
	for (let i = final.value.length - 1; i >= input.length; i--) if (items[i]._zod.optout === "optional" && final.value[i] === void 0) final.value.length = i;
	else break;
	return final;
}
var $ZodRecord = /*@__PURE__*/ $constructor("$ZodRecord", (inst, def) => {
	$ZodType.init(inst, def);
	const memo = globalConfig.memoizer;
	memo?.attach(inst);
	inst._zod.parse = (payload, ctx) => {
		const input = payload.value;
		if (!isPlainObject(input)) {
			payload.issues.push({
				expected: "record",
				code: "invalid_type",
				input,
				inst
			});
			return payload;
		}
		const proms = [];
		const values = def.keyType._zod.values;
		if (values && !def.partial) {
			payload.value = memo ? memo.alloc(inst, payload, {}, ctx) : {};
			const recordKeys = /* @__PURE__ */ new Set();
			for (const key of values) if (typeof key === "string" || typeof key === "number" || typeof key === "symbol") {
				recordKeys.add(typeof key === "number" ? key.toString() : key);
				if (key === "__proto__") continue;
				const keyResult = def.keyType._zod.run({
					value: key,
					issues: []
				}, ctx);
				if (keyResult instanceof Promise) throw new Error("Async schemas not supported in object keys currently");
				if (keyResult.issues.length) {
					payload.issues.push({
						code: "invalid_key",
						origin: "record",
						issues: keyResult.issues.map((iss) => finalizeIssue(iss, ctx, config())),
						input: key,
						path: [key],
						inst
					});
					continue;
				}
				const outKey = keyResult.value;
				if (outKey === "__proto__") continue;
				const result = def.valueType._zod.run({
					value: input[key],
					issues: []
				}, ctx);
				if (result instanceof Promise) proms.push(result.then((result) => {
					if (result.issues.length) payload.issues.push(...prefixIssues(key, result.issues));
					payload.value[outKey] = result.value;
				}));
				else {
					if (result.issues.length) payload.issues.push(...prefixIssues(key, result.issues));
					payload.value[outKey] = result.value;
				}
			}
			let unrecognized;
			for (const key in input) if (!recordKeys.has(key)) {
				if (def.mode === "loose") {
					if (key === "__proto__") continue;
					payload.value[key] = input[key];
				} else {
					unrecognized = unrecognized ?? [];
					unrecognized.push(key);
				}
			}
			if (unrecognized && unrecognized.length > 0) payload.issues.push({
				code: "unrecognized_keys",
				input,
				inst,
				keys: unrecognized,
				continue: true
			});
		} else {
			payload.value = memo ? memo.alloc(inst, payload, {}, ctx) : {};
			let unrecognized;
			for (const key of Reflect.ownKeys(input)) {
				if (key === "__proto__") continue;
				if (!Object.prototype.propertyIsEnumerable.call(input, key)) continue;
				let keyResult = def.keyType._zod.run({
					value: key,
					issues: []
				}, ctx);
				if (keyResult instanceof Promise) throw new Error("Async schemas not supported in object keys currently");
				if (typeof key === "string" && number$1.test(key) && keyResult.issues.length) {
					const retryResult = def.keyType._zod.run({
						value: Number(key),
						issues: []
					}, ctx);
					if (retryResult instanceof Promise) throw new Error("Async schemas not supported in object keys currently");
					if (retryResult.issues.length === 0) keyResult = retryResult;
				}
				if (keyResult.issues.length) {
					if (def.mode === "loose") payload.value[key] = input[key];
					else if (values) {
						unrecognized = unrecognized ?? [];
						unrecognized.push(key);
					} else payload.issues.push({
						code: "invalid_key",
						origin: "record",
						issues: keyResult.issues.map((iss) => finalizeIssue(iss, ctx, config())),
						input: key,
						path: [key],
						inst
					});
					continue;
				}
				const outKey = keyResult.value;
				if (outKey === "__proto__") continue;
				const result = def.valueType._zod.run({
					value: input[key],
					issues: []
				}, ctx);
				if (result instanceof Promise) proms.push(result.then((result) => {
					if (result.issues.length) payload.issues.push(...prefixIssues(key, result.issues));
					payload.value[outKey] = result.value;
				}));
				else {
					if (result.issues.length) payload.issues.push(...prefixIssues(key, result.issues));
					payload.value[outKey] = result.value;
				}
			}
			if (unrecognized && unrecognized.length > 0) payload.issues.push({
				code: "unrecognized_keys",
				input,
				inst,
				keys: unrecognized,
				continue: true
			});
		}
		if (proms.length) return Promise.all(proms).then(() => payload);
		return payload;
	};
});
var $ZodEnum = /*@__PURE__*/ $constructor("$ZodEnum", (inst, def) => {
	$ZodType.init(inst, def);
	const values = getEnumValues(def.entries);
	const valuesSet = new Set(values);
	inst._zod.values = valuesSet;
	defineLazyInternal(inst, "pattern", (zod) => {
		const patternValues = getEnumValues(zod.def.entries).filter((k) => propertyKeyTypes.has(typeof k));
		return new RegExp(patternValues.length ? `^(${patternValues.map((o) => escapeRegex(o.toString())).join("|")})$` : "^[^\\s\\S]$");
	});
	inst._zod.parse = (payload, _ctx) => {
		const input = payload.value;
		if (valuesSet.has(input)) return payload;
		payload.issues.push({
			code: "invalid_value",
			values,
			input,
			inst
		});
		return payload;
	};
});
var $ZodLiteral = /*@__PURE__*/ $constructor("$ZodLiteral", (inst, def) => {
	$ZodType.init(inst, def);
	const values = new Set(def.values);
	inst._zod.values = values;
	defineLazyInternal(inst, "pattern", (zod) => {
		const vals = zod.def.values;
		return new RegExp(vals.length ? `^(${vals.map((o) => typeof o === "string" ? escapeRegex(o) : o ? escapeRegex(o.toString()) : String(o)).join("|")})$` : "^[^\\s\\S]$");
	});
	inst._zod.parse = (payload, _ctx) => {
		const input = payload.value;
		if (values.has(input)) return payload;
		payload.issues.push({
			code: "invalid_value",
			values: def.values,
			input,
			inst
		});
		return payload;
	};
});
var $ZodTransform = /*@__PURE__*/ $constructor("$ZodTransform", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.optin = "optional";
	globalConfig.memoizer?.guard(inst);
	inst._zod.parse = (payload, ctx) => {
		if (ctx.direction === "backward") throw new $ZodEncodeError(inst.constructor.name);
		const _out = def.transform(payload.value, payload);
		if (ctx.async) return (_out instanceof Promise ? _out : Promise.resolve(_out)).then((output) => {
			payload.value = output;
			return payload;
		});
		if (_out instanceof Promise) throw new $ZodAsyncError();
		payload.value = _out;
		return payload;
	};
});
function handleOptionalResult(payload, result) {
	payload.value = result.issues.length ? void 0 : result.value;
	return payload;
}
var $ZodOptional = /*@__PURE__*/ $constructor("$ZodOptional", (inst, def) => {
	$ZodType.init(inst, def);
	defineLazyInternal(inst, "optin", (zod) => zod.def.innerType._zod.optin === "defaulted" ? "defaulted" : "optional");
	inst._zod.optout = "optional";
	defineLazyInternal(inst, "values", (zod) => {
		const values = zod.def.innerType._zod.values;
		return values ? /* @__PURE__ */ new Set([...values, void 0]) : void 0;
	});
	defineLazyInternal(inst, "pattern", (zod) => {
		const pattern = zod.def.innerType._zod.pattern;
		return pattern ? new RegExp(`^(${cleanRegex(pattern.source)})?$`) : void 0;
	});
	inst._zod.parse = (payload, ctx) => {
		if (payload.value === void 0) {
			if (def.innerType._zod.optin !== "defaulted") return payload;
			const result = def.innerType._zod.run({
				value: payload.value,
				issues: []
			}, ctx);
			if (result instanceof Promise) return result.then((result) => handleOptionalResult(payload, result));
			return handleOptionalResult(payload, result);
		}
		return def.innerType._zod.run(payload, ctx);
	};
});
var $ZodExactOptional = /*@__PURE__*/ $constructor("$ZodExactOptional", (inst, def) => {
	$ZodOptional.init(inst, def);
	defineLazyInternal(inst, "values", (zod) => zod.def.innerType._zod.values);
	defineLazyInternal(inst, "pattern", (zod) => zod.def.innerType._zod.pattern);
	inst._zod.parse = (payload, ctx) => {
		return def.innerType._zod.run(payload, ctx);
	};
});
var $ZodNullable = /*@__PURE__*/ $constructor("$ZodNullable", (inst, def) => {
	$ZodType.init(inst, def);
	defineLazyInternal(inst, "optin", (zod) => zod.def.innerType._zod.optin);
	defineLazyInternal(inst, "optout", (zod) => zod.def.innerType._zod.optout);
	defineLazyInternal(inst, "pattern", (zod) => {
		const pattern = zod.def.innerType._zod.pattern;
		return pattern ? new RegExp(`^(${cleanRegex(pattern.source)}|null)$`) : void 0;
	});
	defineLazyInternal(inst, "values", (zod) => {
		return zod.def.innerType._zod.values ? /* @__PURE__ */ new Set([...zod.def.innerType._zod.values, null]) : void 0;
	});
	inst._zod.parse = (payload, ctx) => {
		if (payload.value === null) return payload;
		return def.innerType._zod.run(payload, ctx);
	};
});
var $ZodDefault = /*@__PURE__*/ $constructor("$ZodDefault", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.optin = "defaulted";
	defineLazyInternal(inst, "values", (zod) => zod.def.innerType._zod.values);
	inst._zod.parse = (payload, ctx) => {
		if (ctx.direction === "backward") return def.innerType._zod.run(payload, ctx);
		if (payload.value === void 0) {
			payload.value = def.defaultValue;
			/**
			* $ZodDefault returns the default value immediately in forward direction.
			* It doesn't pass the default value into the validator ("prefault"). There's no reason to pass the default value through validation. The validity of the default is enforced by TypeScript statically. Otherwise, it's the responsibility of the user to ensure the default is valid. In the case of pipes with divergent in/out types, you can specify the default on the `in` schema of your ZodPipe to set a "prefault" for the pipe.   */
			return payload;
		}
		const result = def.innerType._zod.run(payload, ctx);
		if (result instanceof Promise) return result.then((result) => handleDefaultResult(result, def));
		return handleDefaultResult(result, def);
	};
});
function handleDefaultResult(payload, def) {
	if (payload.value === void 0) payload.value = def.defaultValue;
	return payload;
}
var $ZodPrefault = /*@__PURE__*/ $constructor("$ZodPrefault", (inst, def) => {
	$ZodType.init(inst, def);
	inst._zod.optin = "defaulted";
	defineLazyInternal(inst, "values", (zod) => zod.def.innerType._zod.values);
	inst._zod.parse = (payload, ctx) => {
		if (ctx.direction === "backward") return def.innerType._zod.run(payload, ctx);
		if (payload.value === void 0) payload.value = def.defaultValue;
		return def.innerType._zod.run(payload, ctx);
	};
});
var $ZodNonOptional = /*@__PURE__*/ $constructor("$ZodNonOptional", (inst, def) => {
	$ZodType.init(inst, def);
	defineLazyInternal(inst, "values", (zod) => {
		const v = zod.def.innerType._zod.values;
		return v ? new Set([...v].filter((x) => x !== void 0)) : void 0;
	});
	inst._zod.parse = (payload, ctx) => {
		const result = def.innerType._zod.run(payload, ctx);
		if (result instanceof Promise) return result.then((result) => handleNonOptionalResult(result, inst));
		return handleNonOptionalResult(result, inst);
	};
});
function handleNonOptionalResult(payload, inst) {
	if (!payload.issues.length && payload.value === void 0) payload.issues.push({
		code: "invalid_type",
		expected: "nonoptional",
		input: payload.value,
		inst
	});
	return payload;
}
function handleCatchResult(payload, result, def, ctx) {
	if (!result.issues.length) {
		payload.value = result.value;
		if (result.memo) payload.memo = true;
		return payload;
	}
	payload.value = def.catchValue({
		...result,
		value: payload.value,
		error: { issues: result.issues.map((iss) => finalizeIssue(iss, ctx, config())) },
		input: payload.value
	});
	return payload;
}
var $ZodCatch = /*@__PURE__*/ $constructor("$ZodCatch", (inst, def) => {
	$ZodType.init(inst, def);
	defineLazyInternal(inst, "optin", (zod) => zod.def.innerType._zod.optin === "defaulted" ? "defaulted" : "optional");
	defineLazyInternal(inst, "optout", (zod) => zod.def.innerType._zod.optout);
	defineLazyInternal(inst, "values", (zod) => zod.def.innerType._zod.values);
	inst._zod.parse = (payload, ctx) => {
		if (ctx.direction === "backward") return def.innerType._zod.run(payload, ctx);
		const result = def.innerType._zod.run({
			value: payload.value,
			issues: []
		}, ctx);
		if (result instanceof Promise) return result.then((result) => handleCatchResult(payload, result, def, ctx));
		return handleCatchResult(payload, result, def, ctx);
	};
});
var $ZodPipe = /*@__PURE__*/ $constructor("$ZodPipe", (inst, def) => {
	$ZodType.init(inst, def);
	defineLazyInternal(inst, "values", (zod) => zod.def.in._zod.values);
	defineLazyInternal(inst, "optin", (zod) => zod.def.in._zod.optin);
	defineLazyInternal(inst, "optout", (zod) => zod.def.out._zod.optout);
	defineLazyInternal(inst, "propValues", (zod) => zod.def.in._zod.propValues);
	inst._zod.parse = (payload, ctx) => {
		if (ctx.direction === "backward") {
			const right = def.out._zod.run(payload, ctx);
			if (right instanceof Promise) return right.then((right) => handlePipeResult(right, def.in, ctx));
			return handlePipeResult(right, def.in, ctx);
		}
		const left = def.in._zod.run(payload, ctx);
		if (left instanceof Promise) return left.then((left) => handlePipeResult(left, def.out, ctx));
		return handlePipeResult(left, def.out, ctx);
	};
});
function handlePipeResult(left, next, ctx) {
	if (left.issues.some((iss) => iss.code !== "unrecognized_keys")) {
		left.aborted = true;
		return left;
	}
	return next._zod.run({
		value: left.value,
		issues: left.issues
	}, ctx);
}
var $ZodReadonly = /*@__PURE__*/ $constructor("$ZodReadonly", (inst, def) => {
	$ZodType.init(inst, def);
	defineLazyInternal(inst, "propValues", (zod) => zod.def.innerType._zod.propValues);
	defineLazyInternal(inst, "values", (zod) => zod.def.innerType._zod.values);
	defineLazyInternal(inst, "optin", (zod) => zod.def.innerType?._zod?.optin);
	defineLazyInternal(inst, "optout", (zod) => zod.def.innerType?._zod?.optout);
	inst._zod.parse = (payload, ctx) => {
		if (ctx.direction === "backward") return def.innerType._zod.run(payload, ctx);
		const result = def.innerType._zod.run(payload, ctx);
		if (result instanceof Promise) return result.then(handleReadonlyResult);
		return handleReadonlyResult(result);
	};
});
function handleReadonlyResult(payload) {
	if (!payload.memo) payload.value = Object.freeze(payload.value);
	return payload;
}
var $ZodCustom = /*@__PURE__*/ $constructor("$ZodCustom", (inst, def) => {
	$ZodCheck.init(inst, def);
	$ZodType.init(inst, def);
	inst._zod.parse = (payload, _) => {
		return payload;
	};
	inst._zod.check = (payload) => {
		const input = payload.value;
		const r = def.fn(input);
		if (r instanceof Promise) return r.then((r) => handleRefineResult(r, payload, input, inst));
		handleRefineResult(r, payload, input, inst);
	};
});
function handleRefineResult(result, payload, input, inst) {
	if (!result) {
		const _iss = {
			code: "custom",
			input,
			inst,
			path: [...inst._zod.def.path ?? []],
			continue: !inst._zod.def.abort
		};
		if (inst._zod.def.params) _iss.params = inst._zod.def.params;
		payload.issues.push(issue(_iss));
	}
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/memoizer.js
var $ZodCyclicError = class extends Error {
	constructor() {
		super(`Cannot parse a reference cycle that closes through a transform`);
		this.name = "ZodCyclicError";
	}
};
/** Keyed off the context object every schema in one parse call already shares. */
var STATE = "~memo";
var NO_ISSUES = [];
function isRef(value) {
	return value !== null && typeof value === "object";
}
function cloneIssues(issues) {
	return issues.map((iss) => iss.path ? {
		...iss,
		path: iss.path.slice()
	} : { ...iss });
}
var recursive = /*@__PURE__*/ new WeakMap();
/** What the walk established, in order of certainty: ordered so the strongest answer among children wins. */
var NONE = 0;
var ASSUMED = 1;
var PROVEN = 2;
/** Whether this schema's subtree contains a cycle, so one parse can re-enter it. */
function isRecursive(inst, stack, resolve) {
	const cached = recursive.get(inst);
	if (cached !== void 0) return cached ? PROVEN : NONE;
	if (stack.has(inst)) return PROVEN;
	stack.add(inst);
	let result = NONE;
	const check = (child) => {
		if (result !== PROVEN && child?._zod) {
			const answer = isRecursive(child, stack, resolve);
			if (answer > result) result = answer;
		}
	};
	const shape = (sh, spread) => {
		let answer = NONE;
		for (const key of Reflect.ownKeys(sh)) {
			const desc = Object.getOwnPropertyDescriptor(sh, key);
			if (spread && !desc.enumerable) continue;
			const child = desc.get ? ASSUMED : desc.value?._zod ? isRecursive(desc.value, stack, resolve) : NONE;
			if (child > answer) answer = child;
		}
		return answer;
	};
	const merge = (answer) => {
		if (answer > result) result = answer;
	};
	const def = inst._zod.def;
	switch (def.type) {
		case "object": {
			const raw = rawShape(def);
			merge(raw ? shape(raw, true) : ASSUMED);
			check(def.catchall);
			break;
		}
		case "array":
			check(def.element);
			break;
		case "tuple":
			for (const el of def.items) check(el);
			check(def.rest);
			break;
		case "record":
		case "map":
			check(def.keyType);
			check(def.valueType);
			break;
		case "set":
			check(def.valueType);
			break;
		case "union":
			for (const el of def.options) check(el);
			break;
		case "intersection":
			check(def.left);
			check(def.right);
			break;
		case "optional":
		case "nullable":
		case "default":
		case "prefault":
		case "catch":
		case "readonly":
		case "nonoptional":
		case "promise":
		case "success":
			check(def.innerType);
			break;
		case "pipe":
			check(def.in);
			check(def.out);
			break;
		case "function":
			check(def.input);
			check(def.output);
			break;
		case "lazy": {
			const inner = def._cachedInner ?? (resolve ? inst._zod.innerType : void 0);
			merge(inner ? isRecursive(inner, stack, false) : ASSUMED);
			break;
		}
		case "template_literal":
		case "string":
		case "number":
		case "int":
		case "boolean":
		case "bigint":
		case "symbol":
		case "undefined":
		case "null":
		case "void":
		case "never":
		case "any":
		case "unknown":
		case "date":
		case "nan":
		case "enum":
		case "literal":
		case "file":
		case "transform":
		case "custom": break;
		default: for (const key in def) {
			const desc = Object.getOwnPropertyDescriptor(def, key);
			if (!desc || desc.get) continue;
			const value = desc.value;
			if (!value || typeof value !== "object") continue;
			if (value._zod) check(value);
			else if (Array.isArray(value)) for (const el of value) check(el);
		}
	}
	stack.delete(inst);
	return settle(inst, result);
}
/** An assumed answer must not outlive the resolution that settles it, so only a certain one is cached. */
function settle(inst, answer) {
	if (answer !== ASSUMED) recursive.set(inst, answer === PROVEN);
	return answer;
}
function bucketFor(state, inst) {
	let bucket = state.buckets.get(inst);
	if (!bucket) {
		bucket = /* @__PURE__ */ new WeakMap();
		state.buckets.set(inst, bucket);
	}
	return bucket;
}
var handoff;
var open = [];
var memo = {
	alloc(_inst, payload, empty) {
		const bucket = handoff;
		if (!bucket) return empty;
		handoff = void 0;
		const entry = {
			value: empty,
			issues: null
		};
		bucket.set(payload.value, entry);
		open.push(entry);
		return empty;
	},
	guard(inst) {
		var _a;
		(_a = inst._zod).deferred ?? (_a.deferred = []);
		inst._zod.deferred.push(() => {
			const base = inst._zod.parse;
			const wrapped = (payload, ctx) => {
				if (ctx.direction !== "backward" && isBackEdge(ctx, payload.value)) throw new $ZodCyclicError();
				return base(payload, ctx);
			};
			inst._zod.parse = wrapped;
			if (inst._zod.run === base) inst._zod.run = wrapped;
		});
	},
	attach(inst) {
		var _a;
		let isRecursiveInst;
		let rechecked = false;
		let lastCtx;
		let lastBucket;
		(_a = inst._zod).deferred ?? (_a.deferred = []);
		inst._zod.deferred.push(() => {
			const base = inst._zod.parse;
			const wrapped = (payload, ctx) => {
				if (isRecursiveInst === void 0) {
					const walked = isRecursive(inst, /* @__PURE__ */ new Set(), false);
					if (walked === NONE) {
						inst._zod.parse = base;
						if (inst._zod.run === wrapped) inst._zod.run = base;
						return base(payload, ctx);
					}
					if (walked === PROVEN || rechecked) isRecursiveInst = true;
					else rechecked = true;
				}
				const input = payload.value;
				if (!isRef(input)) return base(payload, ctx);
				let state = ctx[STATE];
				if (!state) {
					state = {
						buckets: /* @__PURE__ */ new WeakMap(),
						backEdges: void 0
					};
					ctx[STATE] = state;
				}
				let bucket;
				if (lastCtx === ctx) bucket = lastBucket;
				else {
					bucket = bucketFor(state, inst);
					lastCtx = ctx;
					lastBucket = bucket;
				}
				const hit = bucket.get(input);
				if (hit) {
					payload.value = hit.value;
					if (hit.issues) {
						if (hit.issues.length) payload.issues.push(...cloneIssues(hit.issues));
					} else {
						payload.memo = true;
						state.backEdges ?? (state.backEdges = /* @__PURE__ */ new WeakSet());
						state.backEdges.add(hit.value);
					}
					return payload;
				}
				handoff = bucket;
				const depth = open.length;
				const result = base(payload, ctx);
				handoff = void 0;
				const entry = open.length > depth ? open.pop() : void 0;
				if (result instanceof Promise) return result.then((r) => {
					if (entry) entry.issues = r.issues.length ? cloneIssues(r.issues) : NO_ISSUES;
					return r;
				});
				if (entry) entry.issues = result.issues.length ? cloneIssues(result.issues) : NO_ISSUES;
				return result;
			};
			inst._zod.parse = wrapped;
			if (inst._zod.run === base) inst._zod.run = wrapped;
		});
	}
};
/** The memoizer that gives containers cycle support. `zod` installs it by default; `zod/mini` opts in with `config({ memoizer: memoizer() })`. */
function memoizer() {
	return memo;
}
/** Whether this value is a node a back-edge resolved to before it finished. */
function isBackEdge(ctx, value) {
	const backEdges = ctx[STATE]?.backEdges;
	return backEdges !== void 0 && isRef(value) && backEdges.has(value);
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/locales/en.js
var error = () => {
	const Sizable = {
		string: {
			unit: "characters",
			verb: "to have"
		},
		file: {
			unit: "bytes",
			verb: "to have"
		},
		array: {
			unit: "items",
			verb: "to have"
		},
		set: {
			unit: "items",
			verb: "to have"
		},
		map: {
			unit: "entries",
			verb: "to have"
		}
	};
	function getSizing(origin) {
		return Sizable[origin] ?? null;
	}
	const FormatDictionary = {
		regex: "input",
		email: "email address",
		url: "URL",
		emoji: "emoji",
		uuid: "UUID",
		uuidv4: "UUIDv4",
		uuidv6: "UUIDv6",
		nanoid: "nanoid",
		guid: "GUID",
		cuid: "cuid",
		cuid2: "cuid2",
		ulid: "ULID",
		xid: "XID",
		ksuid: "KSUID",
		datetime: "ISO datetime",
		date: "ISO date",
		time: "ISO time",
		duration: "ISO duration",
		ipv4: "IPv4 address",
		ipv6: "IPv6 address",
		mac: "MAC address",
		cidrv4: "IPv4 range",
		cidrv6: "IPv6 range",
		base64: "base64-encoded string",
		base64url: "base64url-encoded string",
		json_string: "JSON string",
		e164: "E.164 number",
		currency_code: "currency code",
		credit_card: "credit card number",
		iban: "IBAN",
		jwt: "JWT",
		template_literal: "input"
	};
	const TypeDictionary = { nan: "NaN" };
	function getTypeName(type, input) {
		if (type === "number" && typeof input === "number" && !Number.isFinite(input)) return String(input);
		return TypeDictionary[type] ?? type;
	}
	return (issue) => {
		switch (issue.code) {
			case "invalid_type": return `Invalid input: expected ${getTypeName(issue.expected)}, received ${getTypeName(parsedType(issue.input), issue.input)}`;
			case "invalid_value":
				if (issue.values.length === 1) return `Invalid input: expected ${stringifyPrimitive(issue.values[0])}`;
				return `Invalid option: expected one of ${joinValues(issue.values, "|")}`;
			case "too_big": {
				const adj = issue.exact ? "exactly " : issue.inclusive ? "<=" : "<";
				const sizing = getSizing(issue.origin);
				if (sizing) return `Too big: expected ${issue.origin ?? "value"} to have ${adj}${issue.maximum.toString()} ${sizing.unit ?? "elements"}`;
				return `Too big: expected ${issue.origin ?? "value"} to be ${adj}${issue.maximum.toString()}`;
			}
			case "too_small": {
				const adj = issue.exact ? "exactly " : issue.inclusive ? ">=" : ">";
				const sizing = getSizing(issue.origin);
				if (sizing) return `Too small: expected ${issue.origin} to have ${adj}${issue.minimum.toString()} ${sizing.unit}`;
				return `Too small: expected ${issue.origin} to be ${adj}${issue.minimum.toString()}`;
			}
			case "invalid_format": {
				const _issue = issue;
				if (_issue.format === "starts_with") return `Invalid string: must start with "${_issue.prefix}"`;
				if (_issue.format === "ends_with") return `Invalid string: must end with "${_issue.suffix}"`;
				if (_issue.format === "includes") return `Invalid string: must include "${_issue.includes}"`;
				if (_issue.format === "regex") return `Invalid string: must match pattern ${_issue.pattern}`;
				return `Invalid ${FormatDictionary[_issue.format] ?? issue.format}`;
			}
			case "not_multiple_of": return `Invalid number: must be a multiple of ${issue.divisor}`;
			case "unrecognized_keys": return `Unrecognized key${issue.keys.length > 1 ? "s" : ""}: ${joinValues(issue.keys, ", ")}`;
			case "invalid_key": return `Invalid key in ${issue.origin}`;
			case "invalid_union":
				if (issue.options && Array.isArray(issue.options) && issue.options.length > 0) return `Invalid discriminator value. Expected ${issue.options.map((o) => `'${o}'`).join(" | ")}`;
				if (issue.inclusive === false) return "Invalid input: more than one option matched";
				return "Invalid input";
			case "invalid_element": return `Invalid value in ${issue.origin}`;
			default: return `Invalid input`;
		}
	};
};
function en_default() {
	return { localeError: error() };
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/registries.js
var _a;
var $ZodRegistry = class {
	constructor() {
		this._map = /* @__PURE__ */ new WeakMap();
		this._idmap = /* @__PURE__ */ new Map();
	}
	add(schema, ..._meta) {
		const meta = _meta[0];
		this._map.set(schema, meta);
		if (meta && typeof meta === "object" && "id" in meta) this._idmap.set(meta.id, schema);
		return this;
	}
	clear() {
		this._map = /* @__PURE__ */ new WeakMap();
		this._idmap = /* @__PURE__ */ new Map();
		return this;
	}
	remove(schema) {
		const meta = this._map.get(schema);
		if (meta && typeof meta === "object" && "id" in meta) this._idmap.delete(meta.id);
		this._map.delete(schema);
		return this;
	}
	get(schema) {
		const p = schema._zod.parent;
		if (p) {
			const pm = { ...this.get(p) ?? {} };
			delete pm.id;
			const f = {
				...pm,
				...this._map.get(schema)
			};
			return Object.keys(f).length ? f : void 0;
		}
		return this._map.get(schema);
	}
	has(schema) {
		return this._map.has(schema);
	}
};
function registry() {
	return new $ZodRegistry();
}
(_a = globalThis).__zod_globalRegistry ?? (_a.__zod_globalRegistry = registry());
var globalRegistry = globalThis.__zod_globalRegistry;
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/api.js
function snapshotChecks(def) {
	if (def.checks) def.checks = [...def.checks];
	return def;
}
// @__NO_SIDE_EFFECTS__
function _string(Class, params) {
	return new Class(snapshotChecks({
		type: "string",
		...normalizeParams(params)
	}));
}
// @__NO_SIDE_EFFECTS__
function _email(Class, params) {
	return new Class({
		type: "string",
		format: "email",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _guid(Class, params) {
	return new Class({
		type: "string",
		format: "guid",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _uuid(Class, params) {
	return new Class({
		type: "string",
		format: "uuid",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _uuidv4(Class, params) {
	return new Class({
		type: "string",
		format: "uuid",
		check: "string_format",
		abort: false,
		version: "v4",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _uuidv6(Class, params) {
	return new Class({
		type: "string",
		format: "uuid",
		check: "string_format",
		abort: false,
		version: "v6",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _uuidv7(Class, params) {
	return new Class({
		type: "string",
		format: "uuid",
		check: "string_format",
		abort: false,
		version: "v7",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _url(Class, params) {
	return new Class({
		type: "string",
		format: "url",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _emoji(Class, params) {
	return new Class({
		type: "string",
		format: "emoji",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _nanoid(Class, params) {
	return new Class({
		type: "string",
		format: "nanoid",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
/**
* @deprecated CUID v1 is deprecated by its authors due to information leakage
* (timestamps embedded in the id). Use {@link _cuid2} instead.
* See https://github.com/paralleldrive/cuid.
*/
// @__NO_SIDE_EFFECTS__
function _cuid(Class, params) {
	return new Class({
		type: "string",
		format: "cuid",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _cuid2(Class, params) {
	return new Class({
		type: "string",
		format: "cuid2",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _ulid(Class, params) {
	return new Class({
		type: "string",
		format: "ulid",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _xid(Class, params) {
	return new Class({
		type: "string",
		format: "xid",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _ksuid(Class, params) {
	return new Class({
		type: "string",
		format: "ksuid",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _ipv4(Class, params) {
	return new Class({
		type: "string",
		format: "ipv4",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _ipv6(Class, params) {
	return new Class({
		type: "string",
		format: "ipv6",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _cidrv4(Class, params) {
	return new Class({
		type: "string",
		format: "cidrv4",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _cidrv6(Class, params) {
	return new Class({
		type: "string",
		format: "cidrv6",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _base64(Class, params) {
	return new Class({
		type: "string",
		format: "base64",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _base64url(Class, params) {
	return new Class({
		type: "string",
		format: "base64url",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _e164(Class, params) {
	return new Class({
		type: "string",
		format: "e164",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _jwt(Class, params) {
	return new Class({
		type: "string",
		format: "jwt",
		check: "string_format",
		abort: false,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _isoDateTime(Class, params) {
	return new Class({
		type: "string",
		format: "datetime",
		check: "string_format",
		offset: false,
		local: false,
		precision: null,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _isoDate(Class, params) {
	return new Class({
		type: "string",
		format: "date",
		check: "string_format",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _isoTime(Class, params) {
	return new Class({
		type: "string",
		format: "time",
		check: "string_format",
		precision: null,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _isoDuration(Class, params) {
	return new Class({
		type: "string",
		format: "duration",
		check: "string_format",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _number(Class, params) {
	return new Class(snapshotChecks({
		type: "number",
		checks: [],
		...normalizeParams(params)
	}));
}
// @__NO_SIDE_EFFECTS__
function _int(Class, params) {
	return new Class({
		type: "number",
		check: "number_format",
		abort: false,
		format: "safeint",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _boolean(Class, params) {
	return new Class({
		type: "boolean",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _null$1(Class, params) {
	return new Class({
		type: "null",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _unknown(Class) {
	return new Class({ type: "unknown" });
}
// @__NO_SIDE_EFFECTS__
function _never(Class, params) {
	return new Class({
		type: "never",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _lt(value, params) {
	return new $ZodCheckLessThan({
		check: "less_than",
		...normalizeParams(params),
		value,
		inclusive: false
	});
}
// @__NO_SIDE_EFFECTS__
function _lte(value, params) {
	return new $ZodCheckLessThan({
		check: "less_than",
		...normalizeParams(params),
		value,
		inclusive: true
	});
}
// @__NO_SIDE_EFFECTS__
function _gt(value, params) {
	return new $ZodCheckGreaterThan({
		check: "greater_than",
		...normalizeParams(params),
		value,
		inclusive: false
	});
}
// @__NO_SIDE_EFFECTS__
function _gte(value, params) {
	return new $ZodCheckGreaterThan({
		check: "greater_than",
		...normalizeParams(params),
		value,
		inclusive: true
	});
}
// @__NO_SIDE_EFFECTS__
function _multipleOf(value, params) {
	return new $ZodCheckMultipleOf({
		check: "multiple_of",
		...normalizeParams(params),
		value
	});
}
// @__NO_SIDE_EFFECTS__
function _maxLength(maximum, params) {
	return new $ZodCheckMaxLength({
		check: "max_length",
		...normalizeParams(params),
		maximum
	});
}
// @__NO_SIDE_EFFECTS__
function _minLength(minimum, params) {
	return new $ZodCheckMinLength({
		check: "min_length",
		...normalizeParams(params),
		minimum
	});
}
// @__NO_SIDE_EFFECTS__
function _length(length, params) {
	return new $ZodCheckLengthEquals({
		check: "length_equals",
		...normalizeParams(params),
		length
	});
}
// @__NO_SIDE_EFFECTS__
function _regex(pattern, params) {
	return new $ZodCheckRegex({
		check: "string_format",
		format: "regex",
		...normalizeParams(params),
		pattern
	});
}
// @__NO_SIDE_EFFECTS__
function _lowercase(params) {
	return new $ZodCheckLowerCase({
		check: "string_format",
		format: "lowercase",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _uppercase(params) {
	return new $ZodCheckUpperCase({
		check: "string_format",
		format: "uppercase",
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _includes(includes, params) {
	return new $ZodCheckIncludes({
		check: "string_format",
		format: "includes",
		...normalizeParams(params),
		includes
	});
}
// @__NO_SIDE_EFFECTS__
function _startsWith(prefix, params) {
	return new $ZodCheckStartsWith({
		check: "string_format",
		format: "starts_with",
		...normalizeParams(params),
		prefix
	});
}
// @__NO_SIDE_EFFECTS__
function _endsWith(suffix, params) {
	return new $ZodCheckEndsWith({
		check: "string_format",
		format: "ends_with",
		...normalizeParams(params),
		suffix
	});
}
// @__NO_SIDE_EFFECTS__
function _overwrite(tx) {
	return new $ZodCheckOverwrite({
		check: "overwrite",
		tx
	});
}
// @__NO_SIDE_EFFECTS__
function _normalize(form) {
	return /* @__PURE__ */ _overwrite((input) => input.normalize(form));
}
// @__NO_SIDE_EFFECTS__
function _trim() {
	return /* @__PURE__ */ _overwrite((input) => input.trim());
}
// @__NO_SIDE_EFFECTS__
function _toLowerCase() {
	return /* @__PURE__ */ _overwrite((input) => input.toLowerCase());
}
// @__NO_SIDE_EFFECTS__
function _toUpperCase() {
	return /* @__PURE__ */ _overwrite((input) => input.toUpperCase());
}
// @__NO_SIDE_EFFECTS__
function _slugify() {
	return /* @__PURE__ */ _overwrite((input) => slugify(input));
}
// @__NO_SIDE_EFFECTS__
function _array(Class, element, params) {
	return new Class({
		type: "array",
		element,
		...normalizeParams(params)
	});
}
// @__NO_SIDE_EFFECTS__
function _refine(Class, fn, _params) {
	return new Class({
		type: "custom",
		check: "custom",
		fn,
		...normalizeParams(_params)
	});
}
// @__NO_SIDE_EFFECTS__
function _superRefine(fn, params) {
	const ch = /* @__PURE__ */ _check((payload) => {
		payload.addIssue = (issue$2) => {
			if (typeof issue$2 === "string") payload.issues.push(issue(issue$2, payload.value, ch._zod.def));
			else {
				const _issue = issue$2;
				if (_issue.fatal) _issue.continue = false;
				_issue.code ?? (_issue.code = "custom");
				if (!("input" in _issue)) _issue.input = payload.value;
				_issue.inst ?? (_issue.inst = ch);
				_issue.continue ?? (_issue.continue = !ch._zod.def.abort);
				payload.issues.push(issue(_issue));
			}
		};
		return fn(payload.value, payload);
	}, params);
	return ch;
}
// @__NO_SIDE_EFFECTS__
function _check(fn, params) {
	const ch = new $ZodCheck({
		check: "custom",
		...normalizeParams(params)
	});
	ch._zod.check = fn;
	return ch;
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/to-json-schema.js
function assignProps(target, ...sources) {
	for (const source of sources) for (const key of Reflect.ownKeys(source)) if (Object.prototype.propertyIsEnumerable.call(source, key)) assignProp(target, key, source[key]);
	return target;
}
function initializeContext(params) {
	let target = params?.target ?? "draft-2020-12";
	if (target === "draft-4") target = "draft-04";
	if (target === "draft-7") target = "draft-07";
	return {
		processors: params.processors ?? {},
		metadataRegistry: params?.metadata ?? globalRegistry,
		target,
		unrepresentable: params?.unrepresentable ?? "throw",
		override: params?.override ?? (() => {}),
		io: params?.io ?? "output",
		counter: 0,
		seen: /* @__PURE__ */ new Map(),
		sharedDefsExtractedFor: void 0,
		sharedEmitDoneFor: void 0,
		cycles: params?.cycles ?? "ref",
		reused: params?.reused ?? "inline",
		intersections: [],
		deferred: [],
		external: params?.external ?? void 0
	};
}
/**
* Applies the `unrepresentable` setting at a site that has no JSON Schema equivalent. Throws
* `message` unless the setting (or the handler's return value) says otherwise. Returns `true` if a
* custom JSON Schema was written into `json`, in which case the caller must not write its own.
*/
function handleUnrepresentable(schema, ctx, json, params, message) {
	const result = typeof ctx.unrepresentable === "function" ? ctx.unrepresentable({
		zodSchema: schema,
		path: params.path,
		message
	}) : ctx.unrepresentable;
	if (result === "any") return false;
	if (result === void 0 || result === "throw") throw new Error(message);
	Object.assign(json, result);
	return true;
}
function processSchema(schema, ctx, _params = {
	path: [],
	schemaPath: []
}) {
	var _a;
	const def = schema._zod.def;
	const seen = ctx.seen.get(schema);
	if (seen) {
		seen.count++;
		if (_params.schemaPath.includes(schema)) seen.cycle = _params.path;
		return seen.schema;
	}
	const result = {
		schema: {},
		count: 1,
		cycle: void 0,
		path: _params.path
	};
	ctx.seen.set(schema, result);
	ctx.sharedDefsExtractedFor = void 0;
	ctx.sharedEmitDoneFor = void 0;
	const overrideSchema = schema._zod.toJSONSchema?.();
	if (overrideSchema) result.schema = overrideSchema;
	else {
		const params = {
			..._params,
			schemaPath: [..._params.schemaPath, schema],
			path: _params.path
		};
		if (schema._zod.processJSONSchema) schema._zod.processJSONSchema(ctx, result.schema, params);
		else {
			const _json = result.schema;
			const processor = ctx.processors[def.type];
			if (!processor) throw new Error(`[toJSONSchema]: Non-representable type encountered: ${def.type}`);
			processor(schema, ctx, _json, params);
		}
		const parent = schema._zod.parent;
		if (parent) {
			if (!result.ref) result.ref = parent;
			processSchema(parent, ctx, params);
			ctx.seen.get(parent).isParent = true;
		}
	}
	const meta = ctx.metadataRegistry.get(schema);
	if (meta) assignProps(result.schema, meta);
	if (ctx.io === "input" && isTransforming(schema)) {
		delete result.schema.examples;
		delete result.schema.default;
	}
	if (ctx.io === "input" && "_prefault" in result.schema) (_a = result.schema).default ?? (_a.default = result.schema._prefault);
	delete result.schema._prefault;
	return ctx.seen.get(schema).schema;
}
function encodeJSONPointerSegment(segment) {
	return segment.replace(/~/g, "~0").replace(/\//g, "~1");
}
function extractDefs(ctx, schema) {
	const root = ctx.seen.get(schema);
	if (!root) throw new Error("Unprocessed schema. This is a bug in Zod.");
	if (ctx.external && ctx.sharedDefsExtractedFor === ctx.external) return;
	const idToSchema = /* @__PURE__ */ new Map();
	for (const entry of ctx.seen.entries()) {
		const id = ctx.metadataRegistry.get(entry[0])?.id;
		if (id) {
			const existing = idToSchema.get(id);
			if (existing && existing !== entry[0]) throw new Error(`Duplicate schema id "${id}" detected during JSON Schema conversion. Two different schemas cannot share the same id when converted together.`);
			idToSchema.set(id, entry[0]);
		}
	}
	const makeURI = (entry) => {
		const defsSegment = ctx.target === "draft-2020-12" ? "$defs" : "definitions";
		if (ctx.external) {
			const externalId = ctx.external.registry.get(entry[0])?.id;
			const uriGenerator = ctx.external.uri ?? ((id) => id);
			if (externalId) return { ref: uriGenerator(externalId) };
			const id = entry[1].defId ?? entry[1].schema.id ?? `schema${ctx.counter++}`;
			entry[1].defId = id;
			return {
				defId: id,
				ref: `${uriGenerator("__shared")}#/${defsSegment}/${encodeJSONPointerSegment(id)}`
			};
		}
		const uriPrefix = `#`;
		const defUriPrefix = `${uriPrefix}/${defsSegment}/`;
		if (entry[1] === root && !entry[1].schema.id) return { ref: uriPrefix };
		const defId = entry[1].schema.id ?? `__schema${ctx.counter++}`;
		return {
			defId,
			ref: defUriPrefix + encodeJSONPointerSegment(defId)
		};
	};
	const extractToDef = (entry) => {
		if (entry[1].schema.$ref) return;
		const seen = entry[1];
		const { ref, defId } = makeURI(entry);
		seen.def = { ...seen.schema };
		if (defId) seen.defId = defId;
		const schema = seen.schema;
		for (const key in schema) delete schema[key];
		schema.$ref = ref;
	};
	if (ctx.cycles === "throw") for (const entry of ctx.seen.entries()) {
		const seen = entry[1];
		if (seen.cycle) throw new Error(`Cycle detected: #/${seen.cycle?.join("/")}/<root>

Set the \`cycles\` parameter to \`"ref"\` to resolve cyclical schemas with defs.`);
	}
	for (const entry of ctx.seen.entries()) {
		const seen = entry[1];
		if (schema === entry[0]) {
			extractToDef(entry);
			continue;
		}
		if (ctx.external) {
			const ext = ctx.external.registry.get(entry[0])?.id;
			if (schema !== entry[0] && ext) {
				extractToDef(entry);
				continue;
			}
		}
		if (ctx.metadataRegistry.get(entry[0])?.id) {
			extractToDef(entry);
			continue;
		}
		if (seen.cycle) {
			extractToDef(entry);
			continue;
		}
		if (seen.count > 1) {
			if (ctx.reused === "ref") extractToDef(entry);
		}
	}
	if (ctx.external) ctx.sharedDefsExtractedFor = ctx.external;
}
/** Rewrites `anyOf: [{type: "a"}, {type: "b"}]` to `type: ["a", "b"]`, which every JSON Schema draft treats as equivalent and most consumers render far better for the nullable case. Only branches that are a bare type assertion qualify — anything carrying a constraint, `$ref`, `const` or metadata is left alone. Runs after `flattenRef`, so a branch an override decorated or `$defs` extraction turned into a `$ref` is no longer bare and correctly stays in `anyOf`. `oneOf` is excluded: `integer` and `number` overlap, so "exactly one" and "at least one" are not the same there. OpenAPI 3.0 is excluded: its `type` must be a single string. */
function compactTypeUnion(schema) {
	const options = schema.anyOf;
	if (!Array.isArray(options) || options.length === 0 || schema.type !== void 0) return;
	const types = [];
	for (const option of options) {
		if (!option || typeof option !== "object") return;
		compactTypeUnion(option);
		const keys = Object.keys(option);
		if (keys.length !== 1 || keys[0] !== "type") return;
		const type = option.type;
		for (const member of Array.isArray(type) ? type : [type]) {
			if (typeof member !== "string") return;
			if (!types.includes(member)) types.push(member);
		}
	}
	delete schema.anyOf;
	schema.type = types.length === 1 ? types[0] : types;
}
/** Keywords `foldIntersection` knows how to combine. Anything else — `$ref`, `patternProperties`,
* an annotation like `description` — makes a member unfoldable, so a constraint this does not
* understand leaves the `allOf` alone instead of being silently dropped or misattributed. */
var FOLDABLE_KEYS = /* @__PURE__ */ new Set([
	"type",
	"properties",
	"required",
	"additionalProperties"
]);
var UNION_KEYS = ["oneOf", "anyOf"];
/** A member's constraint on a key it does not declare itself. A `catchall` states one; `false`, an absent `additionalProperties`, and the empty schema a loose object emits state nothing. */
function undeclaredConstraint(member) {
	const extra = member.additionalProperties;
	if (extra === void 0 || extra === false || typeof extra !== "object" || extra === null) return null;
	return Object.keys(extra).length ? extra : null;
}
/** Combines object members into the single object they describe together, or returns `null` if any of them carries a keyword outside {@link FOLDABLE_KEYS}. */
function foldObjects(members) {
	const objects = [];
	for (const member of members) {
		if (typeof member !== "object" || member.type !== "object") return null;
		for (const key in member) if (!FOLDABLE_KEYS.has(key)) return null;
		objects.push(member);
	}
	const properties = {};
	const required = /* @__PURE__ */ new Set();
	for (const object of objects) {
		for (const key in object.properties) {
			if (Object.prototype.hasOwnProperty.call(properties, key)) continue;
			const parts = [];
			for (const other of objects) {
				const part = other.properties?.[key] ?? undeclaredConstraint(other);
				if (part === null || part === void 0) continue;
				if (!parts.some((seen) => JSON.stringify(seen) === JSON.stringify(part))) parts.push(part);
			}
			assignProp(properties, key, parts.length === 1 ? parts[0] : foldObjects(parts) ?? { allOf: parts });
		}
		for (const key of object.required ?? []) required.add(key);
	}
	const folded = {
		type: "object",
		properties
	};
	if (required.size) folded.required = [...required];
	if (objects.every((object) => object.additionalProperties === false)) folded.additionalProperties = false;
	else {
		const constraints = [];
		for (const object of objects) {
			const constraint = undeclaredConstraint(object);
			if (constraint && !constraints.some((seen) => JSON.stringify(seen) === JSON.stringify(constraint))) constraints.push(constraint);
		}
		if (constraints.length === 1) folded.additionalProperties = constraints[0];
		else if (constraints.length > 1) folded.additionalProperties = { allOf: constraints };
	}
	return folded;
}
/** `additionalProperties` in an `allOf` member sees only that member's own `properties`, so two
* closed object members reject each other's keys and the schema validates nothing. Zod's parser
* pools the key sets instead — `handleIntersectionResults` reports a key as unrecognized only when
* *every* side rejects it — so the emitted schema has to pool them too, and folding the members
* into one object is the encoding that says so on every target.
*
* This runs from `finalize`, after `extractDefs`, which is what keeps it clear of the `$ref`
* machinery: a member extracted into `$defs` is already a `$ref` by now and declines to fold, so it
* keeps its reference and its own closedness rather than being inlined as a stale copy. */
function foldIntersection(json) {
	const allOf = json.allOf;
	if (!Array.isArray(allOf) || allOf.length < 2) return;
	for (const key of FOLDABLE_KEYS) if (key in json) return;
	const unions = allOf.filter((m) => UNION_KEYS.some((k) => Array.isArray(m[k])));
	let folded = null;
	if (!unions.length) folded = foldObjects(allOf);
	else {
		const union = unions[0];
		const keyword = UNION_KEYS.find((k) => Array.isArray(union[k]));
		if (Object.keys(union).length !== 1) return;
		const rest = allOf.filter((m) => m !== union);
		const branches = union[keyword].map((branch) => foldObjects([...rest, branch]));
		if (branches.some((b) => !b)) return;
		folded = { [keyword]: branches };
	}
	if (!folded) return;
	delete json.allOf;
	assignProps(json, folded);
}
function finalize(ctx, schema) {
	const root = ctx.seen.get(schema);
	if (!root) throw new Error("Unprocessed schema. This is a bug in Zod.");
	const flattenRef = (zodSchema) => {
		const seen = ctx.seen.get(zodSchema);
		if (seen.ref === null) return;
		const schema = seen.def ?? seen.schema;
		const _cached = { ...schema };
		const ref = seen.ref;
		seen.ref = null;
		if (ref) {
			flattenRef(ref);
			const refSeen = ctx.seen.get(ref);
			const refSchema = refSeen.schema;
			if (refSchema.$ref && (ctx.target === "draft-07" || ctx.target === "draft-04" || ctx.target === "openapi-3.0")) {
				schema.allOf = schema.allOf ?? [];
				schema.allOf.push(refSchema);
			} else assignProps(schema, refSchema);
			assignProps(schema, _cached);
			if (zodSchema._zod.parent === ref) for (const key in schema) {
				if (key === "$ref" || key === "allOf") continue;
				if (!(key in _cached)) delete schema[key];
			}
			if (refSchema.$ref && refSeen.def) for (const key in schema) {
				if (key === "$ref" || key === "allOf") continue;
				if (key in refSeen.def && JSON.stringify(schema[key]) === JSON.stringify(refSeen.def[key])) delete schema[key];
			}
		}
		const parent = zodSchema._zod.parent;
		if (parent && parent !== ref) {
			flattenRef(parent);
			const parentSeen = ctx.seen.get(parent);
			if (parentSeen?.schema.$ref) {
				schema.$ref = parentSeen.schema.$ref;
				if (parentSeen.def) for (const key in schema) {
					if (key === "$ref" || key === "allOf") continue;
					if (key in parentSeen.def && JSON.stringify(schema[key]) === JSON.stringify(parentSeen.def[key])) delete schema[key];
				}
			}
		}
		ctx.override({
			zodSchema,
			jsonSchema: schema,
			path: seen.path ?? []
		});
	};
	if (!ctx.external || ctx.sharedEmitDoneFor !== ctx.external) {
		for (const entry of [...ctx.seen.entries()].reverse()) flattenRef(entry[0]);
		if (ctx.target !== "openapi-3.0") for (const entry of ctx.seen.entries()) compactTypeUnion(entry[1].def ?? entry[1].schema);
		for (const rewrite of ctx.deferred) rewrite();
		if (ctx.intersections.length) {
			const carriers = /* @__PURE__ */ new Map();
			for (const seen of ctx.seen.values()) for (const json of [seen.schema, seen.def]) {
				const allOf = json?.allOf;
				if (!Array.isArray(allOf)) continue;
				const existing = carriers.get(allOf);
				if (existing) existing.push(json);
				else carriers.set(allOf, [json]);
			}
			for (const allOf of ctx.intersections) for (const json of carriers.get(allOf) ?? []) foldIntersection(json);
		}
	}
	const result = {};
	if (ctx.target === "draft-2020-12") result.$schema = "https://json-schema.org/draft/2020-12/schema";
	else if (ctx.target === "draft-07") result.$schema = "http://json-schema.org/draft-07/schema#";
	else if (ctx.target === "draft-04") result.$schema = "http://json-schema.org/draft-04/schema#";
	else if (ctx.target === "openapi-3.0") {}
	if (ctx.external?.uri) {
		const id = ctx.external.registry.get(schema)?.id;
		if (!id) throw new Error("Schema is missing an `id` property");
		result.$id = ctx.external.uri(id);
	}
	assignProps(result, root.defId ? root.schema : root.def ?? root.schema);
	const rootMetaId = ctx.metadataRegistry.get(schema)?.id;
	if (rootMetaId !== void 0 && result.id === rootMetaId) delete result.id;
	const defs = ctx.external?.defs ?? {};
	if (!ctx.external || ctx.sharedEmitDoneFor !== ctx.external) for (const entry of ctx.seen.entries()) {
		const seen = entry[1];
		if (seen.def && seen.defId) {
			if (seen.def.id === seen.defId) delete seen.def.id;
			assignProp(defs, seen.defId, seen.def);
		}
	}
	if (ctx.external) ctx.sharedEmitDoneFor = ctx.external;
	if (ctx.external) {} else if (Object.keys(defs).length > 0) {
		if (ctx.target === "draft-2020-12") result.$defs = defs;
		else result.definitions = defs;
	}
	try {
		const finalized = JSON.parse(JSON.stringify(result));
		Object.defineProperty(finalized, "~standard", {
			value: {
				...schema["~standard"],
				jsonSchema: {
					input: createStandardJSONSchemaMethod(schema, "input", ctx.processors),
					output: createStandardJSONSchemaMethod(schema, "output", ctx.processors)
				}
			},
			enumerable: false,
			writable: false
		});
		return finalized;
	} catch (_err) {
		throw new Error("Error converting schema to JSON.");
	}
}
function isTransforming(_schema, _ctx) {
	const ctx = _ctx ?? { seen: /* @__PURE__ */ new Set() };
	if (ctx.seen.has(_schema)) return false;
	ctx.seen.add(_schema);
	const def = _schema._zod.def;
	if (def.type === "transform") return true;
	if (def.type === "array") return isTransforming(def.element, ctx);
	if (def.type === "set") return isTransforming(def.valueType, ctx);
	if (def.type === "lazy") return isTransforming(def.getter(), ctx);
	if (def.type === "promise" || def.type === "optional" || def.type === "nonoptional" || def.type === "nullable" || def.type === "readonly" || def.type === "default" || def.type === "prefault" || def.type === "catch") return isTransforming(def.innerType, ctx);
	if (def.type === "intersection") return isTransforming(def.left, ctx) || isTransforming(def.right, ctx);
	if (def.type === "record" || def.type === "map") return isTransforming(def.keyType, ctx) || isTransforming(def.valueType, ctx);
	if (def.type === "pipe") {
		if (_schema._zod.traits.has("$ZodCodec")) return true;
		return isTransforming(def.in, ctx) || isTransforming(def.out, ctx);
	}
	if (def.type === "object") {
		for (const key in def.shape) if (isTransforming(def.shape[key], ctx)) return true;
		return false;
	}
	if (def.type === "union") {
		for (const option of def.options) if (isTransforming(option, ctx)) return true;
		return false;
	}
	if (def.type === "tuple") {
		for (const item of def.items) if (isTransforming(item, ctx)) return true;
		if (def.rest && isTransforming(def.rest, ctx)) return true;
		return false;
	}
	return false;
}
/**
* Creates a toJSONSchema method for a schema instance.
* This encapsulates the logic of initializing context, processing, extracting defs, and finalizing.
*/
var createToJSONSchemaMethod = (schema, processors = {}) => (params) => {
	const ctx = initializeContext({
		...params,
		processors
	});
	processSchema(schema, ctx);
	extractDefs(ctx, schema);
	return finalize(ctx, schema);
};
var createStandardJSONSchemaMethod = (schema, io, processors = {}) => (params) => {
	const { libraryOptions, target } = params ?? {};
	const ctx = initializeContext({
		...libraryOptions ?? {},
		target,
		io,
		processors
	});
	processSchema(schema, ctx);
	extractDefs(ctx, schema);
	return finalize(ctx, schema);
};
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/core/json-schema-processors.js
var narrowMin = (agg, key, value) => {
	if (agg[key] === void 0 || value > agg[key]) agg[key] = value;
};
var narrowMax = (agg, key, value) => {
	if (agg[key] === void 0 || value < agg[key]) agg[key] = value;
};
var narrowBoth = (agg, value) => {
	narrowMin(agg, "minimum", value);
	narrowMax(agg, "maximum", value);
};
var addDivisor = (agg, value) => {
	agg.multipleOf ?? (agg.multipleOf = []);
	if (!agg.multipleOf.includes(value)) agg.multipleOf.push(value);
};
var addPattern = (agg, pattern) => {
	agg.patterns ?? (agg.patterns = /* @__PURE__ */ new Set());
	agg.patterns.add(pattern);
};
var intersectMime = (agg, mime) => {
	agg.mime = agg.mime ? agg.mime.filter((m) => mime.includes(m)) : [...mime];
};
var setFormat = (agg, format) => {
	agg.format = format;
	if (format.includes("int")) agg.isInt = true;
};
var minContributor = (agg, def) => narrowMin(agg, "minimum", def.minimum);
var maxContributor = (agg, def) => narrowMax(agg, "maximum", def.maximum);
var formatContributor = (ranges) => (agg, def) => {
	setFormat(agg, def.format);
	const [minimum, maximum] = ranges[def.format];
	narrowMin(agg, "minimum", minimum);
	narrowMax(agg, "maximum", maximum);
};
var contributors = {
	greater_than: (agg, def) => narrowMin(agg, def.inclusive ? "minimum" : "exclusiveMinimum", def.value),
	less_than: (agg, def) => narrowMax(agg, def.inclusive ? "maximum" : "exclusiveMaximum", def.value),
	multiple_of: (agg, def) => addDivisor(agg, def.value),
	number_format: formatContributor(NUMBER_FORMAT_RANGES),
	bigint_format: formatContributor(BIGINT_FORMAT_RANGES),
	min_length: minContributor,
	max_length: maxContributor,
	length_equals: (agg, def) => narrowBoth(agg, def.length),
	min_size: minContributor,
	max_size: maxContributor,
	size_equals: (agg, def) => narrowBoth(agg, def.size),
	string_format: (agg, def) => {
		setFormat(agg, def.format);
		if (def.pattern) addPattern(agg, def.pattern);
		if (def.format === "base64" || def.format === "base64url") agg.contentEncoding = def.format;
		if (def.local || def.precision === -1) agg.laxFormat = true;
	},
	mime_type: (agg, def) => intersectMime(agg, def.mime)
};
function aggregateChecks(schema) {
	const agg = {};
	const def = schema._zod.def;
	const list = schema._zod.traits.has("$ZodCheck") ? [schema, ...def.checks ?? []] : def.checks ?? [];
	for (const ch of list) contributors[ch._zod.def.check]?.(agg, ch._zod.def);
	const bag = schema._zod.bag;
	if (bag.minimum !== void 0) narrowMin(agg, "minimum", bag.minimum);
	if (bag.exclusiveMinimum !== void 0) narrowMin(agg, "exclusiveMinimum", bag.exclusiveMinimum);
	if (bag.maximum !== void 0) narrowMax(agg, "maximum", bag.maximum);
	if (bag.exclusiveMaximum !== void 0) narrowMax(agg, "exclusiveMaximum", bag.exclusiveMaximum);
	if (bag.multipleOf !== void 0) addDivisor(agg, bag.multipleOf);
	if (bag.format !== void 0) {
		agg.format ?? (agg.format = bag.format);
		if (bag.format.includes("int")) agg.isInt = true;
	}
	if (bag.mime) intersectMime(agg, bag.mime);
	for (const pattern of bag.patterns ?? []) addPattern(agg, pattern);
	return agg;
}
var formatMap = {
	guid: "uuid",
	url: "uri",
	datetime: "date-time",
	json_string: "json-string",
	regex: ""
};
var exactPatterns = /* @__PURE__ */ new Map([[base64Charset, base64], [base64urlCharset, base64url]]);
var exactPattern = (p) => exactPatterns.get(p) ?? p;
var stringProcessor = (schema, ctx, _json, _params) => {
	const json = _json;
	json.type = "string";
	const { minimum, maximum, format, patterns, contentEncoding, laxFormat } = aggregateChecks(schema);
	if (typeof minimum === "number") json.minLength = minimum;
	if (typeof maximum === "number") json.maxLength = maximum;
	if (format) {
		json.format = formatMap[format] ?? format;
		if (json.format === "") delete json.format;
		if (format === "time" || laxFormat) delete json.format;
	}
	if (contentEncoding) json.contentEncoding = contentEncoding;
	if (patterns && patterns.size > 0) {
		const patternList = [...patterns].map(exactPattern);
		if (patternList.length === 1) json.pattern = patternList[0].source;
		else if (patternList.length > 1) json.allOf = [...patternList.map((regex) => ({
			...ctx.target === "draft-07" || ctx.target === "draft-04" || ctx.target === "openapi-3.0" ? { type: "string" } : {},
			pattern: regex.source
		}))];
	}
};
var numberProcessor = (schema, ctx, _json, params) => {
	const json = _json;
	const { minimum, maximum, multipleOf, exclusiveMaximum, exclusiveMinimum, isInt } = aggregateChecks(schema);
	json.type = isInt ? "integer" : "number";
	const exMin = typeof exclusiveMinimum === "number" && exclusiveMinimum >= (minimum ?? Number.NEGATIVE_INFINITY);
	const exMax = typeof exclusiveMaximum === "number" && exclusiveMaximum <= (maximum ?? Number.POSITIVE_INFINITY);
	const legacy = ctx.target === "draft-04" || ctx.target === "openapi-3.0";
	if (exMin) {
		if (legacy) {
			json.minimum = exclusiveMinimum;
			json.exclusiveMinimum = true;
		} else json.exclusiveMinimum = exclusiveMinimum;
	} else if (typeof minimum === "number") json.minimum = minimum;
	if (exMax) {
		if (legacy) {
			json.maximum = exclusiveMaximum;
			json.exclusiveMaximum = true;
		} else json.exclusiveMaximum = exclusiveMaximum;
	} else if (typeof maximum === "number") json.maximum = maximum;
	if (multipleOf) {
		const divisors = /* @__PURE__ */ new Set();
		for (const divisor of multipleOf) if (Number.isFinite(divisor) && divisor !== 0) divisors.add(Math.abs(divisor));
		else handleUnrepresentable(schema, ctx, json, params, `A multipleOf divisor of ${divisor} cannot be represented in JSON Schema`);
		const [first, ...rest] = divisors;
		if (first !== void 0) json.multipleOf = first;
		if (rest.length) json.allOf = [...json.allOf ?? [], ...rest.map((m) => ({ multipleOf: m }))];
	}
};
var booleanProcessor = (_schema, _ctx, json, _params) => {
	json.type = "boolean";
};
var bigintProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "BigInt cannot be represented in JSON Schema");
};
var symbolProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Symbols cannot be represented in JSON Schema");
};
var nullProcessor = (_schema, ctx, json, _params) => {
	if (ctx.target === "openapi-3.0") {
		json.type = "string";
		json.nullable = true;
		json.enum = [null];
	} else json.type = "null";
};
var undefinedProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Undefined cannot be represented in JSON Schema");
};
var voidProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Void cannot be represented in JSON Schema");
};
var neverProcessor = (_schema, _ctx, json, _params) => {
	json.not = {};
};
var anyProcessor = (_schema, _ctx, _json, _params) => {};
var unknownProcessor = (_schema, _ctx, _json, _params) => {};
var dateProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Date cannot be represented in JSON Schema");
};
var enumProcessor = (schema, _ctx, json, _params) => {
	const values = getEnumValues(schema._zod.def.entries);
	if (values.length === 0) {
		json.not = {};
		return;
	}
	if (values.every((v) => typeof v === "number")) json.type = "number";
	if (values.every((v) => typeof v === "string")) json.type = "string";
	json.enum = values;
};
var literalProcessor = (schema, ctx, json, params) => {
	const def = schema._zod.def;
	if (def.values.length === 0) {
		json.not = {};
		return;
	}
	const vals = [];
	for (const val of def.values) if (val === void 0) {
		if (handleUnrepresentable(schema, ctx, json, params, "Literal `undefined` cannot be represented in JSON Schema")) return;
	} else if (typeof val === "bigint") {
		if (handleUnrepresentable(schema, ctx, json, params, "BigInt literals cannot be represented in JSON Schema")) return;
		vals.push(Number(val));
	} else vals.push(val);
	if (vals.length === 0) {} else if (vals.length === 1) {
		const val = vals[0];
		json.type = val === null ? "null" : typeof val;
		if (ctx.target === "draft-04" || ctx.target === "openapi-3.0") json.enum = [val];
		else json.const = val;
	} else {
		if (vals.every((v) => typeof v === "number")) json.type = "number";
		if (vals.every((v) => typeof v === "string")) json.type = "string";
		if (vals.every((v) => typeof v === "boolean")) json.type = "boolean";
		if (vals.every((v) => v === null)) json.type = "null";
		json.enum = vals;
	}
};
var nanProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "NaN cannot be represented in JSON Schema");
};
var templateLiteralProcessor = (schema, _ctx, json, _params) => {
	const _json = json;
	const pattern = schema._zod.pattern;
	if (!pattern) throw new Error("Pattern not found in template literal");
	_json.type = "string";
	_json.pattern = pattern.source;
};
var fileProcessor = (schema, _ctx, json, _params) => {
	const _json = json;
	_json.type = "string";
	_json.format = "binary";
	_json.contentEncoding = "binary";
	const { minimum, maximum, mime } = aggregateChecks(schema);
	if (minimum !== void 0) _json.minLength = minimum;
	if (maximum !== void 0) _json.maxLength = maximum;
	if (!mime) return;
	if (mime.length === 0) _json.not = {};
	else if (mime.length === 1) _json.contentMediaType = mime[0];
	else _json.anyOf = mime.map((m) => ({ contentMediaType: m }));
};
var successProcessor = (_schema, _ctx, json, _params) => {
	json.type = "boolean";
};
var customProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Custom types cannot be represented in JSON Schema");
};
var functionProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Function types cannot be represented in JSON Schema");
};
var transformProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Transforms cannot be represented in JSON Schema");
};
var mapProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Map cannot be represented in JSON Schema");
};
var setProcessor = (schema, ctx, json, params) => {
	handleUnrepresentable(schema, ctx, json, params, "Set cannot be represented in JSON Schema");
};
var arrayProcessor = (schema, ctx, _json, params) => {
	const json = _json;
	const def = schema._zod.def;
	const { minimum, maximum } = aggregateChecks(schema);
	if (typeof minimum === "number") json.minItems = minimum;
	if (typeof maximum === "number") json.maxItems = maximum;
	json.type = "array";
	json.items = processSchema(def.element, ctx, {
		...params,
		path: [...params.path, "items"]
	});
};
function inputOptin(schema) {
	const def = schema._zod.def;
	if (def.type === "pipe" && def.in._zod.traits.has("$ZodTransform")) return inputOptin(def.out);
	if (def.type === "catch") return inputOptin(def.innerType);
	return schema._zod.optin;
}
var objectProcessor = (schema, ctx, _json, params) => {
	const json = _json;
	const def = schema._zod.def;
	const shape = def.shape;
	if (Object.getOwnPropertySymbols(shape).length && handleUnrepresentable(schema, ctx, json, params, "Symbol keys cannot be represented in JSON Schema")) return;
	json.type = "object";
	json.properties = {};
	for (const key in shape) assignProp(json.properties, key, processSchema(shape[key], ctx, {
		...params,
		path: [
			...params.path,
			"properties",
			key
		]
	}));
	const requiredKeys = [];
	for (const key of Object.keys(shape)) {
		const field = def.shape[key];
		if (ctx.io === "input" ? inputOptin(field) === void 0 : field._zod.optout === void 0) requiredKeys.push(key);
	}
	if (requiredKeys.length > 0) json.required = requiredKeys;
	if (def.catchall?._zod.def.type === "never") json.additionalProperties = false;
	else if (!def.catchall) {
		if (ctx.io === "output") json.additionalProperties = false;
	} else if (def.catchall) json.additionalProperties = processSchema(def.catchall, ctx, {
		...params,
		path: [...params.path, "additionalProperties"]
	});
};
var unionProcessor = (schema, ctx, json, params) => {
	const def = schema._zod.def;
	const isExclusive = def.inclusive === false;
	const options = def.options.map((x, i) => processSchema(x, ctx, {
		...params,
		path: [
			...params.path,
			isExclusive ? "oneOf" : "anyOf",
			i
		]
	}));
	if (isExclusive) json.oneOf = options;
	else json.anyOf = options;
};
var intersectionProcessor = (schema, ctx, json, params) => {
	const def = schema._zod.def;
	const a = processSchema(def.left, ctx, {
		...params,
		path: [
			...params.path,
			"allOf",
			0
		]
	});
	const b = processSchema(def.right, ctx, {
		...params,
		path: [
			...params.path,
			"allOf",
			1
		]
	});
	const isSimpleIntersection = (val) => "allOf" in val && Object.keys(val).length === 1;
	const allOf = [...isSimpleIntersection(a) ? a.allOf : [a], ...isSimpleIntersection(b) ? b.allOf : [b]];
	json.allOf = allOf;
	ctx.intersections.push(allOf);
};
var tupleProcessor = (schema, ctx, _json, params) => {
	const json = _json;
	const def = schema._zod.def;
	json.type = "array";
	const prefixPath = ctx.target === "draft-2020-12" ? "prefixItems" : "items";
	const restPath = ctx.target === "draft-2020-12" ? "items" : ctx.target === "openapi-3.0" ? "items" : "additionalItems";
	const prefixItems = def.items.map((x, i) => processSchema(x, ctx, {
		...params,
		path: [
			...params.path,
			prefixPath,
			i
		]
	}));
	const rest = def.rest ? processSchema(def.rest, ctx, {
		...params,
		path: [
			...params.path,
			restPath,
			...ctx.target === "openapi-3.0" ? [def.items.length] : []
		]
	}) : null;
	let minItems = def.items.length;
	while (minItems > 0) {
		const item = def.items[minItems - 1];
		if (!(ctx.io === "input" ? inputOptin(item) !== void 0 : item._zod.optout === "optional")) break;
		minItems--;
	}
	const maxItems = def.items.length;
	const isClosed = !def.rest;
	if (ctx.target === "draft-2020-12") {
		json.prefixItems = prefixItems;
		if (isClosed) json.items = false;
		else if (rest) json.items = rest;
		if (minItems > 0) json.minItems = minItems;
		if (isClosed) json.maxItems = maxItems;
	} else if (ctx.target === "openapi-3.0") {
		json.items = { anyOf: prefixItems };
		if (rest) json.items.anyOf.push(rest);
		if (minItems > 0) json.minItems = minItems;
		if (isClosed) json.maxItems = maxItems;
	} else {
		json.items = prefixItems;
		if (isClosed) json.additionalItems = false;
		else if (rest) json.additionalItems = rest;
		if (minItems > 0) json.minItems = minItems;
		if (isClosed) json.maxItems = maxItems;
	}
	const { minimum, maximum } = aggregateChecks(schema);
	if (typeof minimum === "number") json.minItems = minimum;
	if (typeof maximum === "number") json.maxItems = maximum;
};
/** JSON object keys are always strings, so a numeric record key schema is re-expressed over the
* numeric-string form the record parser matches. Deferred to `finalize`, after the flatten: a key
* behind a wrapper only carries its own `type` before then, and a union key only has its branches.
*
* A numeric bound cannot apply to a property name, so `minimum` and its siblings are dropped rather
* than carried over: keeping them beside `type: "string"` reproduces the match-nothing schema this
* exists to fix. A key that carries one therefore emits wider than the record parses — `z.record(z.number().min(5), V)`
* accepts `"3"` — which is the deliberate trade, since throwing on it would reject an ordinary schema
* outright. */
function stringifyKeyNames(bySchema, json, visited) {
	if (json.$ref) {
		if (visited.has(json)) return json;
		visited.add(json);
		const def = bySchema.get(json)?.def;
		if (!def) return json;
		const inlined = stringifyKeyNames(bySchema, def, visited);
		return inlined === def ? json : inlined;
	}
	for (const keyword of ["anyOf", "oneOf"]) {
		const branches = json[keyword];
		if (!Array.isArray(branches)) continue;
		const mapped = branches.map((branch) => stringifyKeyNames(bySchema, branch, visited));
		if (mapped.some((branch, i) => branch !== branches[i])) json = {
			...json,
			[keyword]: mapped
		};
	}
	const types = Array.isArray(json.type) ? json.type : [json.type];
	const numericType = !types.includes("string") && types.some((t) => t === "number" || t === "integer");
	const values = json.enum ?? (json.const !== void 0 ? [json.const] : void 0);
	if (!numericType && !values?.some((v) => typeof v === "number")) return json;
	const { minimum, maximum, exclusiveMinimum, exclusiveMaximum, multipleOf, format, id, ...rest } = json;
	if (rest.enum) rest.enum = rest.enum.map((v) => typeof v === "number" ? String(v) : v);
	else if (typeof rest.const === "number") rest.const = String(rest.const);
	if (!numericType) return rest;
	rest.type = "string";
	if (!values) rest.pattern = (types.includes("number") ? number$1 : integer).source;
	return rest;
}
/** Every record of one conversion, so the carriers are found in a single pass rather than once per record. */
var pendingRecords = /* @__PURE__ */ new WeakMap();
function rewriteKeyNames(ctx) {
	const bySchema = /* @__PURE__ */ new Map();
	for (const entry of ctx.seen.values()) if (entry.def && !bySchema.has(entry.schema)) bySchema.set(entry.schema, entry);
	const rewrites = /* @__PURE__ */ new Map();
	for (const record of pendingRecords.get(ctx) ?? []) {
		const seen = ctx.seen.get(record);
		const names = (seen?.def ?? seen?.schema)?.propertyNames;
		if (!names || names === true || rewrites.has(names)) continue;
		const rewritten = stringifyKeyNames(bySchema, names, /* @__PURE__ */ new Set());
		if (rewritten !== names) rewrites.set(names, rewritten);
	}
	if (!rewrites.size) return;
	for (const entry of ctx.seen.values()) for (const carrier of [entry.schema, entry.def]) {
		const rewritten = carrier && rewrites.get(carrier.propertyNames);
		if (rewritten) carrier.propertyNames = rewritten;
	}
}
var recordProcessor = (schema, ctx, _json, params) => {
	const json = _json;
	const def = schema._zod.def;
	json.type = "object";
	const keyType = def.keyType;
	const patterns = aggregateChecks(keyType).patterns;
	if (def.mode === "loose" && patterns && patterns.size > 0) {
		const valueSchema = processSchema(def.valueType, ctx, {
			...params,
			path: [
				...params.path,
				"patternProperties",
				"*"
			]
		});
		json.patternProperties = {};
		for (const pattern of patterns) assignProp(json.patternProperties, exactPattern(pattern).source, valueSchema);
	} else {
		if (ctx.target === "draft-07" || ctx.target === "draft-2020-12") {
			json.propertyNames = processSchema(def.keyType, ctx, {
				...params,
				path: [...params.path, "propertyNames"]
			});
			let pending = pendingRecords.get(ctx);
			if (!pending) {
				pending = [];
				pendingRecords.set(ctx, pending);
				ctx.deferred.push(() => rewriteKeyNames(ctx));
			}
			pending.push(schema);
		}
		json.additionalProperties = processSchema(def.valueType, ctx, {
			...params,
			path: [...params.path, "additionalProperties"]
		});
	}
	const keyValues = keyType._zod.values;
	const omittableOnInput = ctx.io === "input" && inputOptin(def.valueType) !== void 0;
	if (keyValues && !def.partial && !omittableOnInput) {
		const validKeyValues = [...keyValues].filter((v) => typeof v === "string" || typeof v === "number");
		if (validKeyValues.length > 0) json.required = validKeyValues.map(String);
	}
};
var nullableProcessor = (schema, ctx, json, params) => {
	const def = schema._zod.def;
	const inner = processSchema(def.innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	if (ctx.target === "openapi-3.0") {
		seen.ref = def.innerType;
		json.nullable = true;
	} else json.anyOf = [inner, { type: "null" }];
};
var nonoptionalProcessor = (schema, ctx, _json, params) => {
	const def = schema._zod.def;
	processSchema(def.innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = def.innerType;
};
/** Round-trips a default value through JSON so the emitted schema is guaranteed to be valid JSON.
* A BigInt has no reliable encoding, so it goes through `unrepresentable` like any other
* unrepresentable value. Returns a sentinel when the caller must not write a default of its own. */
var UNREPRESENTABLE_DEFAULT = Symbol();
function serializeDefaultValue(value, schema, ctx, json, params) {
	let unrepresentable = false;
	const serialized = JSON.stringify(value, (_, val) => {
		if (typeof val !== "bigint") return val;
		unrepresentable = true;
		return null;
	});
	if (!unrepresentable) return JSON.parse(serialized);
	handleUnrepresentable(schema, ctx, json, params, "BigInt defaults cannot be represented in JSON Schema");
	return UNREPRESENTABLE_DEFAULT;
}
var defaultProcessor = (schema, ctx, json, params) => {
	const def = schema._zod.def;
	processSchema(def.innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = def.innerType;
	const value = serializeDefaultValue(def.defaultValue, schema, ctx, json, params);
	if (value !== UNREPRESENTABLE_DEFAULT) json.default = value;
};
var prefaultProcessor = (schema, ctx, json, params) => {
	const def = schema._zod.def;
	processSchema(def.innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = def.innerType;
	if (ctx.io !== "input") return;
	const value = serializeDefaultValue(def.defaultValue, schema, ctx, json, params);
	if (value !== UNREPRESENTABLE_DEFAULT) json._prefault = value;
};
var catchProcessor = (schema, ctx, json, params) => {
	const def = schema._zod.def;
	processSchema(def.innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = def.innerType;
	let catchValue;
	try {
		catchValue = def.catchValue(void 0);
	} catch {
		handleUnrepresentable(schema, ctx, json, params, "Dynamic catch values are not supported in JSON Schema");
		return;
	}
	json.default = catchValue;
};
var pipeProcessor = (schema, ctx, _json, params) => {
	const def = schema._zod.def;
	const inIsTransform = def.in._zod.traits.has("$ZodTransform");
	const innerType = ctx.io === "input" ? inIsTransform ? def.out : def.in : def.out;
	processSchema(innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = innerType;
};
var readonlyProcessor = (schema, ctx, json, params) => {
	const def = schema._zod.def;
	processSchema(def.innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = def.innerType;
	json.readOnly = true;
};
var promiseProcessor = (schema, ctx, _json, params) => {
	const def = schema._zod.def;
	processSchema(def.innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = def.innerType;
};
var optionalProcessor = (schema, ctx, _json, params) => {
	const def = schema._zod.def;
	processSchema(def.innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = def.innerType;
};
var lazyProcessor = (schema, ctx, _json, params) => {
	const innerType = schema._zod.innerType;
	processSchema(innerType, ctx, params);
	const seen = ctx.seen.get(schema);
	seen.ref = innerType;
};
var allProcessors = {
	string: stringProcessor,
	number: numberProcessor,
	boolean: booleanProcessor,
	bigint: bigintProcessor,
	symbol: symbolProcessor,
	null: nullProcessor,
	undefined: undefinedProcessor,
	void: voidProcessor,
	never: neverProcessor,
	any: anyProcessor,
	unknown: unknownProcessor,
	date: dateProcessor,
	enum: enumProcessor,
	literal: literalProcessor,
	nan: nanProcessor,
	template_literal: templateLiteralProcessor,
	file: fileProcessor,
	success: successProcessor,
	custom: customProcessor,
	function: functionProcessor,
	transform: transformProcessor,
	map: mapProcessor,
	set: setProcessor,
	array: arrayProcessor,
	object: objectProcessor,
	union: unionProcessor,
	intersection: intersectionProcessor,
	tuple: tupleProcessor,
	record: recordProcessor,
	nullable: nullableProcessor,
	nonoptional: nonoptionalProcessor,
	default: defaultProcessor,
	prefault: prefaultProcessor,
	catch: catchProcessor,
	pipe: pipeProcessor,
	readonly: readonlyProcessor,
	promise: promiseProcessor,
	optional: optionalProcessor,
	lazy: lazyProcessor
};
function toJSONSchema(input, params) {
	if ("_idmap" in input) {
		const registry = input;
		const ctx = initializeContext({
			...params,
			processors: allProcessors
		});
		const defs = {};
		for (const entry of registry._idmap.entries()) {
			const [_, schema] = entry;
			processSchema(schema, ctx);
		}
		const schemas = {};
		ctx.external = {
			registry,
			uri: params?.uri,
			defs
		};
		for (const entry of registry._idmap.entries()) {
			const [key, schema] = entry;
			extractDefs(ctx, schema);
			assignProp(schemas, key, finalize(ctx, schema));
		}
		if (Object.keys(defs).length > 0) schemas.__shared = { [ctx.target === "draft-2020-12" ? "$defs" : "definitions"]: defs };
		return { schemas };
	}
	const ctx = initializeContext({
		...params,
		processors: allProcessors
	});
	processSchema(input, ctx);
	extractDefs(ctx, input);
	return finalize(ctx, input);
}
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/classic/errors.js
var _installedErrorProtos = /* @__PURE__ */ new WeakSet([Object.prototype, Error.prototype]);
function _lazyMethod(proto, key, make) {
	Object.defineProperty(proto, key, {
		configurable: true,
		enumerable: false,
		get() {
			const value = make(this);
			Object.defineProperty(this, key, {
				value,
				configurable: true,
				writable: true
			});
			return value;
		},
		set(value) {
			Object.defineProperty(this, key, {
				value,
				configurable: true,
				writable: true
			});
		}
	});
}
var initializer = (inst, issues) => {
	$ZodError.init(inst, issues);
	inst.name = "ZodError";
	const proto = Object.getPrototypeOf(inst);
	if (_installedErrorProtos.has(proto)) return;
	_installedErrorProtos.add(proto);
	_lazyMethod(proto, "format", (self) => (mapper) => formatError(self, mapper));
	_lazyMethod(proto, "flatten", (self) => (mapper) => flattenError(self, mapper));
	_lazyMethod(proto, "addIssue", (self) => (issue) => {
		self.issues.push(issue);
		self.message = JSON.stringify(self.issues, jsonStringifyReplacer, 2);
	});
	_lazyMethod(proto, "addIssues", (self) => (issues) => {
		self.issues.push(...issues);
		self.message = JSON.stringify(self.issues, jsonStringifyReplacer, 2);
	});
	Object.defineProperty(proto, "isEmpty", {
		configurable: true,
		enumerable: false,
		get() {
			return this.issues.length === 0;
		}
	});
};
var ZodRealError = /*@__PURE__*/ $constructor("ZodError", initializer, void 0, { Parent: Error });
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/classic/parse.js
var parse = /* @__PURE__ */ _parse(ZodRealError);
var parseAsync = /* @__PURE__ */ _parseAsync(ZodRealError);
var safeParse = /* @__PURE__ */ _safeParse(ZodRealError);
var safeParseAsync = /* @__PURE__ */ _safeParseAsync(ZodRealError);
var encode = /* @__PURE__ */ _encode(ZodRealError);
var decode = /* @__PURE__ */ _decode(ZodRealError);
var encodeAsync = /* @__PURE__ */ _encodeAsync(ZodRealError);
var decodeAsync = /* @__PURE__ */ _decodeAsync(ZodRealError);
var safeEncode = /* @__PURE__ */ _safeEncode(ZodRealError);
var safeDecode = /* @__PURE__ */ _safeDecode(ZodRealError);
var safeEncodeAsync = /* @__PURE__ */ _safeEncodeAsync(ZodRealError);
var safeDecodeAsync = /* @__PURE__ */ _safeDecodeAsync(ZodRealError);
// node_modules/.pnpm/zod@4.6.7/node_modules/zod/v4/classic/schemas.js
function _ensureDefaultLocale() {
	if (!globalConfig.localeError) config(en_default());
}
function _ensureDefaultMemoizer() {
	if (!globalConfig.memoizer) config({ memoizer: memoizer() });
}
var ZodType = /*@__PURE__*/ $constructor("ZodType", (inst, def) => {
	_ensureDefaultLocale();
	$ZodType.init(inst, def);
	inst.def = def;
	inst.type = def.type;
	return inst;
}, {
	check(...chks) {
		const def = this.def;
		return this.clone(mergeDefs(def, { checks: [...def.checks ?? [], ...chks.map((ch) => typeof ch === "function" ? { _zod: {
			check: ch,
			def: { check: "custom" },
			onattach: []
		} } : ch)] }), { parent: true });
	},
	with(...chks) {
		return this.check(...chks);
	},
	clone(def, params) {
		return clone(this, def, params);
	},
	brand() {
		return this;
	},
	register(reg, meta) {
		reg.add(this, meta);
		return this;
	},
	refine(check, params) {
		return this.check(refine(check, params));
	},
	superRefine(refinement, params) {
		return this.check(superRefine(refinement, params));
	},
	overwrite(fn) {
		return this.check(/* @__PURE__ */ _overwrite(fn));
	},
	optional() {
		return optional(this);
	},
	exactOptional() {
		return exactOptional(this);
	},
	nullable() {
		return nullable(this);
	},
	nullish() {
		return optional(nullable(this));
	},
	nonoptional(params) {
		return nonoptional(this, params);
	},
	array() {
		return array(this);
	},
	or(arg) {
		return union([this, arg]);
	},
	and(arg) {
		return intersection(this, arg);
	},
	transform(tx) {
		return pipe(this, transform(tx));
	},
	default(d) {
		return _default(this, d);
	},
	prefault(d) {
		return prefault(this, d);
	},
	catch(params) {
		return _catch(this, params);
	},
	pipe(target) {
		return pipe(this, target);
	},
	readonly() {
		return readonly(this);
	},
	describe(description) {
		const cl = this.clone();
		globalRegistry.add(cl, { description });
		return cl;
	},
	meta(...args) {
		if (args.length === 0) return globalRegistry.get(this);
		const cl = this.clone();
		globalRegistry.add(cl, args[0]);
		return cl;
	},
	isOptional() {
		return this.safeParse(void 0).success;
	},
	isNullable() {
		return this.safeParse(null).success;
	},
	apply(fn, ...args) {
		return args.length === 0 ? fn(this) : fn(this, ...args);
	},
	get "~standard"() {
		return hide(this, "~standard", {
			...standardProps(this),
			jsonSchema: {
				input: createStandardJSONSchemaMethod(this, "input"),
				output: createStandardJSONSchemaMethod(this, "output")
			}
		});
	},
	set "~standard"(value) {
		own(this, "~standard", value);
	},
	parse: function _parse(data, params) {
		return parse(this, data, params, { callee: _parse });
	},
	parseAsync: async function _parseAsync(data, params) {
		return await parseAsync(this, data, params, { callee: _parseAsync });
	},
	safeParse(data, params) {
		return safeParse(this, data, params);
	},
	async safeParseAsync(data, params) {
		return safeParseAsync(this, data, params);
	},
	get spa() {
		return this?.safeParseAsync;
	},
	set spa(value) {
		own(this, "spa", value);
	},
	validate(data, params) {
		return validate(this, data, params);
	},
	validateAsync(data, params) {
		return validateAsync$1(this, data, params);
	},
	encode: function _encode(data, params) {
		return encode(this, data, params, { callee: _encode });
	},
	decode: function _decode(data, params) {
		return decode(this, data, params, { callee: _decode });
	},
	encodeAsync: async function _encodeAsync(data, params) {
		return await encodeAsync(this, data, params, { callee: _encodeAsync });
	},
	decodeAsync: async function _decodeAsync(data, params) {
		return await decodeAsync(this, data, params, { callee: _decodeAsync });
	},
	safeEncode(data, params) {
		return safeEncode(this, data, params);
	},
	safeDecode(data, params) {
		return safeDecode(this, data, params);
	},
	async safeEncodeAsync(data, params) {
		return safeEncodeAsync(this, data, params);
	},
	async safeDecodeAsync(data, params) {
		return safeDecodeAsync(this, data, params);
	},
	toJSONSchema(params) {
		return createToJSONSchemaMethod(this, {})(params);
	},
	get description() {
		return globalRegistry.get(this)?.description;
	},
	get _def() {
		return this._zod.def;
	}
});
/** @internal */
var _ZodString = /*@__PURE__*/ $constructor("_ZodString", (inst, def) => {
	$ZodString.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => stringProcessor(inst, ctx, json, params);
}, /*@__PURE__*/ derived({
	format: (inst) => aggregateChecks(inst).format ?? null,
	minLength: (inst) => aggregateChecks(inst).minimum ?? null,
	maxLength: (inst) => aggregateChecks(inst).maximum ?? null
}, {
	regex(...args) {
		return this.check(/* @__PURE__ */ _regex(...args));
	},
	includes(...args) {
		return this.check(/* @__PURE__ */ _includes(...args));
	},
	startsWith(...args) {
		return this.check(/* @__PURE__ */ _startsWith(...args));
	},
	endsWith(...args) {
		return this.check(/* @__PURE__ */ _endsWith(...args));
	},
	min(...args) {
		return this.check(/* @__PURE__ */ _minLength(...args));
	},
	max(...args) {
		return this.check(/* @__PURE__ */ _maxLength(...args));
	},
	length(...args) {
		return this.check(/* @__PURE__ */ _length(...args));
	},
	nonempty(...args) {
		return this.check(/* @__PURE__ */ _minLength(1, ...args));
	},
	lowercase(params) {
		return this.check(/* @__PURE__ */ _lowercase(params));
	},
	uppercase(params) {
		return this.check(/* @__PURE__ */ _uppercase(params));
	},
	trim() {
		return this.check(/* @__PURE__ */ _trim());
	},
	normalize(...args) {
		return this.check(/* @__PURE__ */ _normalize(...args));
	},
	toLowerCase() {
		return this.check(/* @__PURE__ */ _toLowerCase());
	},
	toUpperCase() {
		return this.check(/* @__PURE__ */ _toUpperCase());
	},
	slugify() {
		return this.check(/* @__PURE__ */ _slugify());
	}
}));
var ZodString = /*@__PURE__*/ $constructor("ZodString", (inst, def) => {
	$ZodString.init(inst, def);
	_ZodString.init(inst, def);
}, {
	email(params) {
		return this.check(/* @__PURE__ */ _email(ZodEmail, params));
	},
	url(params) {
		return this.check(/* @__PURE__ */ _url(ZodURL, params));
	},
	jwt(params) {
		return this.check(/* @__PURE__ */ _jwt(ZodJWT, params));
	},
	emoji(params) {
		return this.check(/* @__PURE__ */ _emoji(ZodEmoji, params));
	},
	guid(params) {
		return this.check(/* @__PURE__ */ _guid(ZodGUID, params));
	},
	uuid(params) {
		return this.check(/* @__PURE__ */ _uuid(ZodUUID, params));
	},
	uuidv4(params) {
		return this.check(/* @__PURE__ */ _uuidv4(ZodUUID, params));
	},
	uuidv6(params) {
		return this.check(/* @__PURE__ */ _uuidv6(ZodUUID, params));
	},
	uuidv7(params) {
		return this.check(/* @__PURE__ */ _uuidv7(ZodUUID, params));
	},
	nanoid(params) {
		return this.check(/* @__PURE__ */ _nanoid(ZodNanoID, params));
	},
	cuid(params) {
		return this.check(/* @__PURE__ */ _cuid(ZodCUID, params));
	},
	cuid2(params) {
		return this.check(/* @__PURE__ */ _cuid2(ZodCUID2, params));
	},
	ulid(params) {
		return this.check(/* @__PURE__ */ _ulid(ZodULID, params));
	},
	base64(params) {
		return this.check(/* @__PURE__ */ _base64(ZodBase64, params));
	},
	base64url(params) {
		return this.check(/* @__PURE__ */ _base64url(ZodBase64URL, params));
	},
	xid(params) {
		return this.check(/* @__PURE__ */ _xid(ZodXID, params));
	},
	ksuid(params) {
		return this.check(/* @__PURE__ */ _ksuid(ZodKSUID, params));
	},
	ipv4(params) {
		return this.check(/* @__PURE__ */ _ipv4(ZodIPv4, params));
	},
	ipv6(params) {
		return this.check(/* @__PURE__ */ _ipv6(ZodIPv6, params));
	},
	cidrv4(params) {
		return this.check(/* @__PURE__ */ _cidrv4(ZodCIDRv4, params));
	},
	cidrv6(params) {
		return this.check(/* @__PURE__ */ _cidrv6(ZodCIDRv6, params));
	},
	e164(params) {
		return this.check(/* @__PURE__ */ _e164(ZodE164, params));
	},
	datetime(params) {
		return this.check(/* @__PURE__ */ _isoDateTime(ZodISODateTime, params));
	},
	date(params) {
		return this.check(/* @__PURE__ */ _isoDate(ZodISODate, params));
	},
	time(params) {
		return this.check(/* @__PURE__ */ _isoTime(ZodISOTime, params));
	},
	duration(params) {
		return this.check(/* @__PURE__ */ _isoDuration(ZodISODuration, params));
	}
});
function string(params) {
	return /* @__PURE__ */ _string(ZodString, params);
}
var ZodStringFormat = /*@__PURE__*/ $constructor("ZodStringFormat", (inst, def) => {
	$ZodStringFormat.init(inst, def);
	_ZodString.init(inst, def);
});
var ZodISODateTime = /*@__PURE__*/ $constructor("ZodISODateTime", (inst, def) => {
	$ZodISODateTime.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodISODate = /*@__PURE__*/ $constructor("ZodISODate", (inst, def) => {
	$ZodISODate.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodISOTime = /*@__PURE__*/ $constructor("ZodISOTime", (inst, def) => {
	$ZodISOTime.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodISODuration = /*@__PURE__*/ $constructor("ZodISODuration", (inst, def) => {
	$ZodISODuration.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodEmail = /*@__PURE__*/ $constructor("ZodEmail", (inst, def) => {
	$ZodEmail.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodGUID = /*@__PURE__*/ $constructor("ZodGUID", (inst, def) => {
	$ZodGUID.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodUUID = /*@__PURE__*/ $constructor("ZodUUID", (inst, def) => {
	$ZodUUID.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodURL = /*@__PURE__*/ $constructor("ZodURL", (inst, def) => {
	$ZodURL.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodEmoji = /*@__PURE__*/ $constructor("ZodEmoji", (inst, def) => {
	$ZodEmoji.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodNanoID = /*@__PURE__*/ $constructor("ZodNanoID", (inst, def) => {
	$ZodNanoID.init(inst, def);
	ZodStringFormat.init(inst, def);
});
/**
* @deprecated CUID v1 is deprecated by its authors due to information leakage
* (timestamps embedded in the id). Use {@link ZodCUID2} instead.
* See https://github.com/paralleldrive/cuid.
*/
var ZodCUID = /*@__PURE__*/ $constructor("ZodCUID", (inst, def) => {
	$ZodCUID.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodCUID2 = /*@__PURE__*/ $constructor("ZodCUID2", (inst, def) => {
	$ZodCUID2.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodULID = /*@__PURE__*/ $constructor("ZodULID", (inst, def) => {
	$ZodULID.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodXID = /*@__PURE__*/ $constructor("ZodXID", (inst, def) => {
	$ZodXID.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodKSUID = /*@__PURE__*/ $constructor("ZodKSUID", (inst, def) => {
	$ZodKSUID.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodIPv4 = /*@__PURE__*/ $constructor("ZodIPv4", (inst, def) => {
	$ZodIPv4.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodIPv6 = /*@__PURE__*/ $constructor("ZodIPv6", (inst, def) => {
	$ZodIPv6.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodCIDRv4 = /*@__PURE__*/ $constructor("ZodCIDRv4", (inst, def) => {
	$ZodCIDRv4.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodCIDRv6 = /*@__PURE__*/ $constructor("ZodCIDRv6", (inst, def) => {
	$ZodCIDRv6.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodBase64 = /*@__PURE__*/ $constructor("ZodBase64", (inst, def) => {
	$ZodBase64.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodBase64URL = /*@__PURE__*/ $constructor("ZodBase64URL", (inst, def) => {
	$ZodBase64URL.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodE164 = /*@__PURE__*/ $constructor("ZodE164", (inst, def) => {
	$ZodE164.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodJWT = /*@__PURE__*/ $constructor("ZodJWT", (inst, def) => {
	$ZodJWT.init(inst, def);
	ZodStringFormat.init(inst, def);
});
var ZodNumber = /*@__PURE__*/ $constructor("ZodNumber", (inst, def) => {
	$ZodNumber.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => numberProcessor(inst, ctx, json, params);
	inst.isFinite = true;
}, /*@__PURE__*/ derived({
	minValue: (inst) => {
		const { minimum, exclusiveMinimum } = aggregateChecks(inst);
		return Math.max(minimum ?? Number.NEGATIVE_INFINITY, exclusiveMinimum ?? Number.NEGATIVE_INFINITY);
	},
	maxValue: (inst) => {
		const { maximum, exclusiveMaximum } = aggregateChecks(inst);
		return Math.min(maximum ?? Number.POSITIVE_INFINITY, exclusiveMaximum ?? Number.POSITIVE_INFINITY);
	},
	isInt: (inst) => {
		const { isInt, multipleOf } = aggregateChecks(inst);
		return !!isInt || !!multipleOf?.some(Number.isSafeInteger);
	},
	format: (inst) => aggregateChecks(inst).format ?? null
}, {
	gt(value, params) {
		return this.check(/* @__PURE__ */ _gt(value, params));
	},
	gte(value, params) {
		return this.check(/* @__PURE__ */ _gte(value, params));
	},
	min(value, params) {
		return this.check(/* @__PURE__ */ _gte(value, params));
	},
	lt(value, params) {
		return this.check(/* @__PURE__ */ _lt(value, params));
	},
	lte(value, params) {
		return this.check(/* @__PURE__ */ _lte(value, params));
	},
	max(value, params) {
		return this.check(/* @__PURE__ */ _lte(value, params));
	},
	int(params) {
		return this.check(int(params));
	},
	safe(params) {
		return this.check(int(params));
	},
	positive(params) {
		return this.check(/* @__PURE__ */ _gt(0, params));
	},
	nonnegative(params) {
		return this.check(/* @__PURE__ */ _gte(0, params));
	},
	negative(params) {
		return this.check(/* @__PURE__ */ _lt(0, params));
	},
	nonpositive(params) {
		return this.check(/* @__PURE__ */ _lte(0, params));
	},
	multipleOf(value, params) {
		return this.check(/* @__PURE__ */ _multipleOf(value, params));
	},
	step(value, params) {
		return this.check(/* @__PURE__ */ _multipleOf(value, params));
	},
	finite() {
		return this;
	}
}));
function number(params) {
	return /* @__PURE__ */ _number(ZodNumber, params);
}
var ZodNumberFormat = /*@__PURE__*/ $constructor("ZodNumberFormat", (inst, def) => {
	$ZodNumberFormat.init(inst, def);
	ZodNumber.init(inst, def);
});
function int(params) {
	return /* @__PURE__ */ _int(ZodNumberFormat, params);
}
var ZodBoolean = /*@__PURE__*/ $constructor("ZodBoolean", (inst, def) => {
	$ZodBoolean.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => booleanProcessor(inst, ctx, json, params);
});
function boolean(params) {
	return /* @__PURE__ */ _boolean(ZodBoolean, params);
}
var ZodNull = /*@__PURE__*/ $constructor("ZodNull", (inst, def) => {
	$ZodNull.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => nullProcessor(inst, ctx, json, params);
});
function _null(params) {
	return /* @__PURE__ */ _null$1(ZodNull, params);
}
var ZodUnknown = /*@__PURE__*/ $constructor("ZodUnknown", (inst, def) => {
	$ZodUnknown.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => void 0;
});
function unknown() {
	return /* @__PURE__ */ _unknown(ZodUnknown);
}
var ZodNever = /*@__PURE__*/ $constructor("ZodNever", (inst, def) => {
	$ZodNever.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => neverProcessor(inst, ctx, json, params);
});
function never(params) {
	return /* @__PURE__ */ _never(ZodNever, params);
}
var ZodArray = /*@__PURE__*/ $constructor("ZodArray", (inst, def) => {
	_ensureDefaultMemoizer();
	$ZodArray.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => arrayProcessor(inst, ctx, json, params);
	inst.element = def.element;
}, {
	min(n, params) {
		return this.check(/* @__PURE__ */ _minLength(n, params));
	},
	nonempty(params) {
		return this.check(/* @__PURE__ */ _minLength(1, params));
	},
	max(n, params) {
		return this.check(/* @__PURE__ */ _maxLength(n, params));
	},
	length(n, params) {
		return this.check(/* @__PURE__ */ _length(n, params));
	},
	unwrap() {
		return this.element;
	}
});
function array(element, params) {
	return /* @__PURE__ */ _array(ZodArray, element, params);
}
var ZodObject = /*@__PURE__*/ $constructor("ZodObject", (inst, def) => {
	_ensureDefaultMemoizer();
	$ZodObjectJIT.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => objectProcessor(inst, ctx, json, params);
	installLazyProp(inst, "shape", (self) => self._zod.def.shape, false);
}, {
	keyof() {
		return _enum(Object.keys(this._zod.def.shape));
	},
	catchall(catchall) {
		return this.clone(mergeDefs(this._zod.def, { catchall }));
	},
	passthrough() {
		return this.clone(mergeDefs(this._zod.def, { catchall: unknown() }));
	},
	loose() {
		return this.clone(mergeDefs(this._zod.def, { catchall: unknown() }));
	},
	strict() {
		return this.clone(mergeDefs(this._zod.def, { catchall: never() }));
	},
	strip() {
		return this.clone(mergeDefs(this._zod.def, { catchall: void 0 }));
	},
	extend(incoming) {
		return extend(this, incoming);
	},
	safeExtend(incoming) {
		return safeExtend(this, incoming);
	},
	merge(other) {
		return merge(this, other);
	},
	pick(mask) {
		return pick(this, mask);
	},
	omit(mask) {
		return omit(this, mask);
	},
	partial(...args) {
		return partial(ZodOptional, this, args[0]);
	},
	exactPartial(...args) {
		return partial(ZodExactOptional, this, args[0], "exactPartial");
	},
	required(...args) {
		return required(ZodNonOptional, this, args[0]);
	}
});
function strictObject(shape, params) {
	return new ZodObject({
		type: "object",
		shape,
		catchall: never(),
		...normalizeParams(params)
	});
}
var ZodUnion = /*@__PURE__*/ $constructor("ZodUnion", (inst, def) => {
	$ZodUnion.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => unionProcessor(inst, ctx, json, params);
	inst.options = def.options;
});
function union(options, params) {
	return new ZodUnion({
		type: "union",
		options,
		...normalizeParams(params)
	});
}
var ZodDiscriminatedUnion = /*@__PURE__*/ $constructor("ZodDiscriminatedUnion", (inst, def) => {
	ZodUnion.init(inst, def);
	$ZodDiscriminatedUnion.init(inst, def);
});
function discriminatedUnion(discriminator, options, params) {
	return new ZodDiscriminatedUnion({
		type: "union",
		options,
		discriminator,
		...normalizeParams(params)
	});
}
var ZodIntersection = /*@__PURE__*/ $constructor("ZodIntersection", (inst, def) => {
	$ZodIntersection.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => intersectionProcessor(inst, ctx, json, params);
});
function intersection(left, right) {
	return new ZodIntersection({
		type: "intersection",
		left,
		right
	});
}
var ZodTuple = /*@__PURE__*/ $constructor("ZodTuple", (inst, def) => {
	_ensureDefaultMemoizer();
	$ZodTuple.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => tupleProcessor(inst, ctx, json, params);
}, {
	rest(rest) {
		return this.clone({
			...this._zod.def,
			rest
		});
	},
	partial() {
		const def = this._zod.def;
		if (def.checks?.length) throw new Error(".partial() cannot be used on tuple schemas containing refinements");
		return this.clone({
			...def,
			items: def.items.map((item) => new ZodOptional({
				type: "optional",
				innerType: item
			}))
		});
	}
});
function tuple(items, _paramsOrRest, _params) {
	const hasRest = _paramsOrRest instanceof $ZodType;
	return new ZodTuple({
		type: "tuple",
		items,
		rest: hasRest ? _paramsOrRest : null,
		...normalizeParams(hasRest ? _params : _paramsOrRest)
	});
}
var ZodRecord = /*@__PURE__*/ $constructor("ZodRecord", (inst, def) => {
	_ensureDefaultMemoizer();
	$ZodRecord.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => recordProcessor(inst, ctx, json, params);
	inst.keyType = def.keyType;
	inst.valueType = def.valueType;
});
function record(keyType, valueType, params) {
	if (!valueType || !valueType._zod) return new ZodRecord({
		type: "record",
		keyType: string(),
		valueType: keyType,
		...normalizeParams(valueType)
	});
	return new ZodRecord({
		type: "record",
		keyType,
		valueType,
		...normalizeParams(params)
	});
}
var ZodEnum = /*@__PURE__*/ $constructor("ZodEnum", (inst, def) => {
	$ZodEnum.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => enumProcessor(inst, ctx, json, params);
	inst.enum = def.entries;
	inst.options = [...inst._zod.values];
	const keys = new Set(Object.keys(def.entries));
	inst.extract = (values, params) => {
		const newEntries = {};
		for (const value of values) if (keys.has(value)) newEntries[value] = def.entries[value];
		else throw new Error(`Key ${value} not found in enum`);
		return new ZodEnum({
			...def,
			checks: [],
			...normalizeParams(params),
			entries: newEntries
		});
	};
	inst.exclude = (values, params) => {
		const newEntries = { ...def.entries };
		for (const value of values) if (keys.has(value)) delete newEntries[value];
		else throw new Error(`Key ${value} not found in enum`);
		return new ZodEnum({
			...def,
			checks: [],
			...normalizeParams(params),
			entries: newEntries
		});
	};
});
function _enum(values, params) {
	return new ZodEnum({
		type: "enum",
		entries: Array.isArray(values) ? Object.fromEntries(values.map((v) => [v, v])) : values,
		...normalizeParams(params)
	});
}
var ZodLiteral = /*@__PURE__*/ $constructor("ZodLiteral", (inst, def) => {
	$ZodLiteral.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => literalProcessor(inst, ctx, json, params);
	inst.values = new Set(def.values);
	Object.defineProperty(inst, "value", { get() {
		if (def.values.length > 1) throw new Error("This schema contains multiple valid literal values. Use `.values` instead.");
		return def.values[0];
	} });
});
function literal(value, params) {
	return new ZodLiteral({
		type: "literal",
		values: Array.isArray(value) ? value : [value],
		...normalizeParams(params)
	});
}
var ZodTransform = /*@__PURE__*/ $constructor("ZodTransform", (inst, def) => {
	_ensureDefaultMemoizer();
	$ZodTransform.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => transformProcessor(inst, ctx, json, params);
	inst._zod.parse = (payload, _ctx) => {
		if (_ctx.direction === "backward") throw new $ZodEncodeError(inst.constructor.name);
		payload.addIssue = (issue$1) => {
			if (typeof issue$1 === "string") payload.issues.push(issue(issue$1, payload.value, def));
			else {
				const _issue = issue$1;
				if (_issue.fatal) _issue.continue = false;
				_issue.code ?? (_issue.code = "custom");
				if (!("input" in _issue)) _issue.input = payload.value;
				_issue.inst ?? (_issue.inst = inst);
				payload.issues.push(issue(_issue));
			}
		};
		const output = def.transform(payload.value, payload);
		if (output instanceof Promise) return output.then((output) => {
			payload.value = output;
			return payload;
		});
		payload.value = output;
		return payload;
	};
});
function transform(fn) {
	return new ZodTransform({
		type: "transform",
		transform: fn
	});
}
var ZodOptional = /*@__PURE__*/ $constructor("ZodOptional", (inst, def) => {
	$ZodOptional.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => optionalProcessor(inst, ctx, json, params);
	inst.unwrap = () => inst._zod.def.innerType;
});
function optional(innerType) {
	return new ZodOptional({
		type: "optional",
		innerType
	});
}
var ZodExactOptional = /*@__PURE__*/ $constructor("ZodExactOptional", (inst, def) => {
	$ZodExactOptional.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => optionalProcessor(inst, ctx, json, params);
	inst.unwrap = () => inst._zod.def.innerType;
});
function exactOptional(innerType) {
	return new ZodExactOptional({
		type: "optional",
		innerType
	});
}
var ZodNullable = /*@__PURE__*/ $constructor("ZodNullable", (inst, def) => {
	$ZodNullable.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => nullableProcessor(inst, ctx, json, params);
	inst.unwrap = () => inst._zod.def.innerType;
});
function nullable(innerType) {
	return new ZodNullable({
		type: "nullable",
		innerType
	});
}
var ZodDefault = /*@__PURE__*/ $constructor("ZodDefault", (inst, def) => {
	$ZodDefault.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => defaultProcessor(inst, ctx, json, params);
	inst.unwrap = () => inst._zod.def.innerType;
	inst.removeDefault = inst.unwrap;
});
function _default(innerType, defaultValue) {
	return new ZodDefault({
		type: "default",
		innerType,
		get defaultValue() {
			return typeof defaultValue === "function" ? defaultValue() : shallowClone(defaultValue);
		}
	});
}
var ZodPrefault = /*@__PURE__*/ $constructor("ZodPrefault", (inst, def) => {
	$ZodPrefault.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => prefaultProcessor(inst, ctx, json, params);
	inst.unwrap = () => inst._zod.def.innerType;
});
function prefault(innerType, defaultValue) {
	return new ZodPrefault({
		type: "prefault",
		innerType,
		get defaultValue() {
			return typeof defaultValue === "function" ? defaultValue() : shallowClone(defaultValue);
		}
	});
}
var ZodNonOptional = /*@__PURE__*/ $constructor("ZodNonOptional", (inst, def) => {
	$ZodNonOptional.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => nonoptionalProcessor(inst, ctx, json, params);
	inst.unwrap = () => inst._zod.def.innerType;
});
function nonoptional(innerType, params) {
	return new ZodNonOptional({
		type: "nonoptional",
		innerType,
		...normalizeParams(params)
	});
}
var ZodCatch = /*@__PURE__*/ $constructor("ZodCatch", (inst, def) => {
	$ZodCatch.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => catchProcessor(inst, ctx, json, params);
	inst.unwrap = () => inst._zod.def.innerType;
	inst.removeCatch = inst.unwrap;
});
function _catch(innerType, catchValue) {
	return new ZodCatch({
		type: "catch",
		innerType,
		catchValue: typeof catchValue === "function" ? catchValue : constantCatch(catchValue)
	});
}
var ZodPipe = /*@__PURE__*/ $constructor("ZodPipe", (inst, def) => {
	$ZodPipe.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => pipeProcessor(inst, ctx, json, params);
	inst.in = def.in;
	inst.out = def.out;
});
function pipe(in_, out) {
	return new ZodPipe({
		type: "pipe",
		in: in_,
		out
	});
}
var ZodReadonly = /*@__PURE__*/ $constructor("ZodReadonly", (inst, def) => {
	$ZodReadonly.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => readonlyProcessor(inst, ctx, json, params);
	inst.unwrap = () => inst._zod.def.innerType;
});
function readonly(innerType) {
	return new ZodReadonly({
		type: "readonly",
		innerType
	});
}
var ZodCustom = /*@__PURE__*/ $constructor("ZodCustom", (inst, def) => {
	$ZodCustom.init(inst, def);
	ZodType.init(inst, def);
	inst._zod.processJSONSchema = (ctx, json, params) => customProcessor(inst, ctx, json, params);
});
function refine(fn, _params = {}) {
	return /* @__PURE__ */ _refine(ZodCustom, fn, _params);
}
function superRefine(fn, params) {
	return /* @__PURE__ */ _superRefine(fn, params);
}
/** A chart's label size, from its fontSize setting. */
var fontSizeOf = (state) => state.fontSize ?? 14;
/** The block the chart reads, 0-based and inclusive, with its header in row `r1`. */
var SheetRange = strictObject({
	sheet: number(),
	r1: number(),
	c1: number(),
	r2: number(),
	c2: number()
});
/** The chart's block in its workbook; `id` names a copy in browser storage from before decks carried the workbook. */
var Datasheet = strictObject({
	id: string().optional(),
	range: SheetRange
});
/** A series of a chart that only names and colours its series. */
var NamedSeries = strictObject({
	name: string().regex(/\S/),
	color: string()
});
var PALETTES = {
	navy: {
		label: "Navy",
		series: [
			"#1E3A5F",
			"#2E6F9E",
			"#7CB4D8",
			"#CBD5E1"
		],
		total: "#2563EB",
		stepSeries: ["#64748B", "#CBD5E1"]
	},
	emerald: {
		label: "Emerald",
		series: [
			"#064E3B",
			"#059669",
			"#6EE7B7",
			"#D1FAE5"
		],
		total: "#047857",
		stepSeries: ["#475569", "#CBD5E1"]
	},
	crimson: {
		label: "Crimson",
		series: [
			"#7F1D1D",
			"#DC2626",
			"#FCA5A5",
			"#E2E8F0"
		],
		total: "#B91C1C",
		stepSeries: ["#52525B", "#D4D4D8"]
	},
	coral: {
		label: "Coral",
		series: [
			"#E06666",
			"#D1D5DB",
			"#4B5563",
			"#A61C1C"
		],
		total: "#A61C1C",
		stepSeries: ["#4B5563", "#D1D5DB"]
	},
	slate: {
		label: "Executive Slate",
		series: [
			"#0F172A",
			"#334155",
			"#64748B",
			"#CBD5E1"
		],
		total: "#0F172A",
		stepSeries: ["#334155", "#94A3B8"]
	}
};
/** Fields every chart state takes besides its own. */
var ChartCommon = strictObject({
	/**
	* The BCP 47 locale of every number and date the chart prints, such as "en-GB", "de-DE" or "fr-FR". Numbers take
	* its decimal mark and thousands grouping ("1,234.5" in en-US, "1.234,5" in de-DE, "1 234,5" in fr-FR) around the
	* chart's own prefix and suffix; dates, a Gantt's milestone, bar, today and date line captions, show the day and
	* abbreviated month name ("1 Mar" in en-GB, "Mar 1" in en-US, with the year only when the timeline spans more
	* than one) and its calendar's month names. Default "en-US".
	*/
	locale: string().optional(),
	/** Group thousands as the locale does ("12,345"); false prints "12345". Default true. */
	grouping: boolean().optional()
});
var numberStyle = {};
/** Runs a synchronous render with the chart's locale and grouping for every number it prints or reads. */
function withNumberStyle(style, run) {
	const prev = numberStyle;
	numberStyle = {
		locale: style?.locale,
		grouping: style?.grouping
	};
	try {
		return run();
	} finally {
		numberStyle = prev;
	}
}
/** A chart's group fallback, drawn in the chart's own locale. */
function chartFallback(state, build) {
	return groupFallback((slide) => withNumberStyle(state, () => build(slide)));
}
var UNDRAWN_SPACES = /[\u202f\u2009]/g;
/** A non-negative number's digits in the chart's locale, with exactly `decimals` fraction digits. */
function digits(abs, decimals) {
	return numberFormat(numberStyle.locale, decimals, numberStyle.grouping ?? true).format(abs).replace(UNDRAWN_SPACES, "\xA0");
}
/** The chart locale's minus sign. */
var minus = () => numberSymbols(numberStyle.locale).minus;
function fmtVal(n, prefix = "", suffix = "", decimals) {
	const sign = n < 0 ? minus() : "";
	const abs = Math.abs(n);
	return `${sign}${prefix}${digits(abs, decimals ?? (Number.isInteger(abs) ? 0 : 1))}${suffix}`;
}
/** The default number format: as many decimals as the most precise datasheet cell, at most 2. */
function dataDecimals(values) {
	let d = 0;
	for (const v of values) {
		if (typeof v !== "number" || !Number.isFinite(v)) continue;
		while (d < 2 && Math.abs(v * 10 ** d - Math.round(v * 10 ** d)) > 1e-6) d++;
	}
	return d;
}
var MONTHS = Array.from({ length: 12 }, (_, m) => dateFormat("en-US", { month: "long" }).format(Date.UTC(2e3, m, 1)).toLowerCase());
var YEAR = "(?:FY|CY)?\\s*'?(\\d{4}|\\d{2})";
var SEP = "[\\s\\-/'.]*";
var MONTH_NAME = "([a-z]{3,})\\.?";
var fullYear = (y) => y.length === 2 ? 2e3 + Number(y) : Number(y);
/** A month's index from its name or an abbreviation of at least three letters (Mar, Sept), else -1. */
var monthOf = (name) => MONTHS.findIndex((m) => m.startsWith(name.toLowerCase()));
/**
* A category label read as a period: its first month (months since year 0) when it names a year, half, quarter or
* month of a year (2024, FY24, 2030E, H1 2024, Q1-24, 1Q24, 2024Q1, Jan-24, January 2024, 2024-01), or no month but
* its length when it names a half, quarter or month without a year (Q3, H1, Mar). Null when it is no period.
*/
function periodOf(label) {
	const l = label.trim();
	const m = (re) => new RegExp("^" + re + "\\s*(?:[A-Z]|\\([A-Z]\\))?$", "i").exec(l);
	let r = m("(?:FY|CY)?\\s*(\\d{4})") ?? m("(?:FY|CY)\\s*'?(\\d{2})");
	if (r) return {
		month: fullYear(r[1]) * 12,
		length: 12
	};
	for (const [letter, length] of [["Q", 3], ["H", 6]]) {
		const n = "([1-" + 12 / length + "])";
		r = m(letter + n + "[\\s\\-/'.]*(?:FY|CY)?\\s*'?(\\d{4}|\\d{2})") ?? m(n + letter + "[\\s\\-/'.]*(?:FY|CY)?\\s*'?(\\d{4}|\\d{2})");
		if (r) return {
			month: fullYear(r[2]) * 12 + (Number(r[1]) - 1) * length,
			length
		};
		r = m("(?:FY|CY)?(\\d{4})" + SEP + letter + n);
		if (r) return {
			month: Number(r[1]) * 12 + (Number(r[2]) - 1) * length,
			length
		};
		if (m(letter + n) ?? m(n + letter)) return {
			month: null,
			length
		};
	}
	r = m(MONTH_NAME + SEP + YEAR);
	if (r && monthOf(r[1]) >= 0) return {
		month: fullYear(r[2]) * 12 + monthOf(r[1]),
		length: 1
	};
	r = m("(\\d{4})[-/.](\\d{1,2})");
	if (r && Number(r[2]) >= 1 && Number(r[2]) <= 12) return {
		month: Number(r[1]) * 12 + Number(r[2]) - 1,
		length: 1
	};
	r = m("(\\d{1,2})[-/.](\\d{4})");
	if (r && Number(r[1]) >= 1 && Number(r[1]) <= 12) return {
		month: Number(r[2]) * 12 + Number(r[1]) - 1,
		length: 1
	};
	r = m(MONTH_NAME);
	return r && monthOf(r[1]) >= 0 ? {
		month: null,
		length: 1
	} : null;
}
/**
* The span a CAGR compounds over: in years (annual) when the caller gives the years, or when both category labels are
* periods (periodOf; periods without a year count one period per category step), else category steps, not years.
*/
function cagrSpan(fromLabel, toLabel, steps, years) {
	if (years !== void 0 && years > 0) return {
		periods: years,
		annual: true
	};
	const [a, b] = [periodOf(fromLabel), periodOf(toLabel)];
	if (a?.month != null && b?.month != null && a.month !== b.month) return {
		periods: Math.abs(b.month - a.month) / 12,
		annual: true
	};
	if (a && b && a.month === null && b.month === null && a.length === b.length) return {
		periods: steps * a.length / 12,
		annual: true
	};
	return {
		periods: steps,
		annual: false
	};
}
/** A CAGR arrow's growth from v0 to v1 `steps` categories apart, per year where `cagrSpan` finds years; null unless both are positive. */
function cagrOf(v0, v1, spec, steps) {
	if (!(v0 > 0 && v1 > 0)) return null;
	const { periods, annual } = cagrSpan(spec.from, spec.to, steps, spec.years);
	return {
		rate: (v1 / v0) ** (1 / periods) - 1,
		annual
	};
}
/** A CAGR arrow's text: the compound rate per year ("+28% p.a."), or per category step when its span is not in years. */
function cagrText(g) {
	return fmtSignedPct(g.rate, 0) + (g.annual ? " p.a." : " per period");
}
function fmtSignedPct(ratio, decimals = 1) {
	const pct = ratio * 100;
	return `${pct > 0 ? "+" : pct < 0 ? minus() : ""}${digits(Math.abs(pct), decimals)}%`;
}
var BOX_POINTS = [
	[
		"box:tl",
		"Top left corner",
		0,
		0
	],
	[
		"box:t",
		"Top centre",
		.5,
		0
	],
	[
		"box:tr",
		"Top right corner",
		1,
		0
	],
	[
		"box:r",
		"Right centre",
		1,
		.5
	],
	[
		"box:br",
		"Bottom right corner",
		1,
		1
	],
	[
		"box:b",
		"Bottom centre",
		.5,
		1
	],
	[
		"box:bl",
		"Bottom left corner",
		0,
		1
	],
	[
		"box:l",
		"Left centre",
		0,
		.5
	]
];
/** The corners and edge centres of an element's box: every element offers these. */
function boxPoints(w, h) {
	return BOX_POINTS.map(([id, label, fx, fy]) => ({
		id,
		label,
		x: fx * w,
		y: fy * h
	}));
}
// src/core/components/agenda.ts
/** A chapter line; level 0 is a chapter, 1 a subchapter, 2 a sub-subchapter. */
var AgendaChapter = strictObject({
	title: string(),
	level: number(),
	/** Split Agenda: this chapter opens a separate agenda, as for an appendix. */
	split: boolean().optional(),
	/** Crossed eye: left out of every agenda but its own slide's. */
	hidden: boolean().optional()
});
var AgendaStyle = _enum([
	"boxed",
	"flat",
	"plain"
]);
var AgendaState = strictObject({
	widthPt: number(),
	heightPt: number(),
	chapters: array(AgendaChapter),
	/** The chapter this agenda slide opens; null shows a plain table of contents. */
	current: string().nullable(),
	/** On a table of contents (no current chapter), which split part it lists; 0 by default. */
	part: number().optional(),
	/** Agenda copies with the same id share one chapter list. */
	agendaId: string(),
	highlightColor: string(),
	fillColor: string(),
	/** Label font size in points (the master's 28pt body size by default). */
	fontSize: number().optional(),
	/** The master's level-1 bullet before each label; true by default. */
	bullets: boolean().optional(),
	/** The list's width in points, or "fit" for as wide as its longest label; the frame's width by default. */
	listWidth: union([number().positive(), literal("fit")]).optional(),
	/** The agenda style: filled bars, a bar on the current chapter only, or text only. */
	style: AgendaStyle.optional(),
	datasheet: Datasheet.optional()
});
var DEFAULT_AGENDA = {
	widthPt: 864,
	heightPt: 392,
	agendaId: "agenda",
	current: null,
	highlightColor: "#A61C1C",
	fillColor: "#E7E6E6",
	chapters: [
		{
			title: "Executive summary",
			level: 0
		},
		{
			title: "Market",
			level: 0
		},
		{
			title: "Market growth",
			level: 1
		},
		{
			title: "Market structure",
			level: 1
		},
		{
			title: "Delivery plan",
			level: 0
		},
		{
			title: "Financials",
			level: 0
		},
		{
			title: "P&L bridge",
			level: 1
		},
		{
			title: "Sensitivities",
			level: 1
		},
		{
			title: "Competitive position",
			level: 0
		},
		{
			title: "Benchmark",
			level: 1
		},
		{
			title: "Portfolio priorities",
			level: 1
		},
		{
			title: "Next steps",
			level: 0
		}
	]
};
var MAX_LEVEL = 2;
/** Each chapter's parent index, from the levels above it; -1 at the top. */
function parents(chapters) {
	const stack = [];
	return chapters.map((c, i) => {
		while (stack.length > 0 && chapters[stack[stack.length - 1]].level >= c.level) stack.pop();
		const parent = stack[stack.length - 1] ?? -1;
		stack.push(i);
		return parent;
	});
}
/**
* The lines on one agenda slide: the current chapter and its ancestors are highlighted, and
* subchapters show only under a highlighted chapter; the others collapse.
*/
function agendaLines(state) {
	const chapters = state.chapters.map((c) => ({
		...c,
		level: Math.max(0, Math.min(MAX_LEVEL, Math.round(c.level)))
	}));
	const parent = parents(chapters);
	const path = /* @__PURE__ */ new Set();
	for (let i = chapters.findIndex((c) => c.title === state.current); i >= 0; i = parent[i]) path.add(i);
	const toc = path.size === 0;
	let k = 0;
	const partOf = chapters.map((c, i) => k += c.split && i > 0 ? 1 : 0);
	const cur = chapters.findIndex((c) => c.title === state.current);
	const part = cur >= 0 ? partOf[cur] : state.part ?? 0;
	return chapters.map((c, index) => ({
		...c,
		index,
		parent: parent[index],
		on: path.has(index)
	})).filter((l) => partOf[l.index] === part && (!l.hidden || path.has(l.index))).filter((l) => toc || l.level === 0 || path.has(l.parent) || path.has(l.index));
}
var BULLET = "•";
/**
* The agenda list: as wide as the box (or `listWidth`, centred in it), each row as tall as its wrapped
* label plus padding. A list too tall for the box takes a smaller font; rows that do not fit even at the smallest
* are dropped, with a reason.
*/
function agendaLayout(state) {
	const lines = agendaLines(state);
	const bullets = state.bullets !== false;
	const at = (fs) => {
		const pad = em(fs, SPACE.gap);
		const hang = lineWidth(BULLET, { size: fs }) + pad;
		const indentOf = (l) => pad + l.level * hang + (bullets ? hang : 0);
		const natural = Math.max(0, ...lines.map((l) => indentOf(l) + lineWidth(l.title, {
			size: fs,
			bold: l.on
		}) + pad));
		const wanted = state.listWidth === "fit" ? natural : state.listWidth ?? state.widthPt;
		const width = Math.min(state.widthPt, wanted);
		const gap = em(fs, SPACE.pad);
		let fits = true;
		const heights = lines.map((l) => {
			const m = measure(l.title, {
				size: fs,
				bold: l.on
			}, width - indentOf(l) - pad);
			if (m.width > width - indentOf(l) - pad + 1e-6) fits = false;
			return m.height + 2 * pad;
		});
		const height = heights.reduce((s, h) => s + h + gap, -gap);
		return {
			fs,
			pad,
			gap,
			hang,
			indentOf,
			width,
			heights,
			height,
			fits: fits && height <= state.heightPt
		};
	};
	const fit = at(largestSize(state.fontSize ?? OFFICE.bodySize, (s) => at(s).fits) ?? 6);
	const top = Math.max(0, (state.heightPt - fit.height) / 2);
	const tops = offsets(fit.heights, top, fit.gap);
	return {
		...fit,
		left: (state.widthPt - fit.width) / 2,
		rows: lines.map((line, i) => ({
			line,
			top: tops[i],
			height: fit.heights[i]
		}))
	};
}
function agendaScene(state) {
	const { fs, pad, gap, hang, width, left, rows, indentOf } = agendaLayout(state);
	const style = state.style ?? "boxed";
	const marks = [frameMark(state.widthPt, state.heightPt)];
	const dropped = [];
	rows.forEach(({ line: l, top, height }, i) => {
		const key = `chapter:${l.index}`;
		const box = rectAt(left, top, width, height);
		if (top + height > state.heightPt) {
			dropped.push({
				text: l.title,
				box,
				reason: "no room for the chapter in the frame"
			});
			return;
		}
		const filled = style === "boxed" || style === "flat" && l.on;
		if (filled) marks.push({
			kind: "rect",
			role: "row",
			key,
			rect: box,
			fill: l.on ? state.highlightColor : state.fillColor
		});
		else if (style === "flat" && i > 0 && !rows[i - 1].line.on) {
			const y = top - gap / 2;
			marks.push(line$1({
				x: left,
				y
			}, {
				x: left + width,
				y
			}, "rule", {
				color: state.fillColor,
				weight: STROKE.axis
			}));
		}
		const color = l.on ? filled ? COLORS.onDark : state.highlightColor : COLORS.ink;
		const textStyle = {
			size: fs,
			bold: l.on,
			color,
			align: "left"
		};
		const x = left + indentOf(l);
		const body = rectAt(x, top + pad, Math.max(0, left + width - pad - x), height - 2 * pad);
		const r = boxText(l.title, textStyle, body, 0, 0, "chapter", key);
		if ("dropped" in r) return void dropped.push(r.dropped);
		marks.push(r.mark);
		if (state.bullets !== false) {
			const b = boxText(BULLET, {
				...textStyle,
				size: r.mark.style.size
			}, rectAt(x - hang, top + pad, hang, height - 2 * pad), 0, 0, "bullet", key);
			if ("mark" in b) marks.push(b.mark);
		}
	});
	return {
		width: state.widthPt,
		height: state.heightPt,
		marks,
		dropped
	};
}
function renderAgenda(slide, state) {
	emit(agendaScene(state), slide);
}
var agendaComponent = {
	type: "reducto.agenda",
	fallback: (state) => chartFallback(state, (slide) => renderAgenda(slide, state))
};
// src/core/components/labels.ts
/** Per-label edits: typed-over text, removed labels, a cell's own number format, and moved labels. */
var LabelOverride = strictObject({
	/** The series name, or "total" for a column total; omitted on charts with one value per category. */
	series: string().optional(),
	category: string(),
	/** Which label: a value (default) or the category's caption under the axis. */
	on: _enum(["value", "category"]).optional(),
	/** Manual text in place of the linked value, shown until restored. */
	text: string().optional(),
	/** Remove the label (Delete on one label). */
	hidden: boolean().optional(),
	/** Number format of this cell only. */
	decimals: number().optional(),
	prefix: string().optional(),
	suffix: string().optional(),
	/** Manual offset in points from the automatic position. */
	dx: number().optional(),
	dy: number().optional(),
	/** Draw a leader line from the label back to its automatic spot. */
	leader: boolean().optional(),
	/** A segment label dragged outside its column: above its top or below its bottom, with a short leader. */
	placement: _enum(["above", "below"]).optional()
});
/** The overrides that name a label, merged in list order. */
function findOverride(list, series, category, on = "value") {
	const hits = (list ?? []).filter((o) => o.category === category && (o.on ?? "value") === on && (on === "category" || (o.series ?? void 0) === (series ?? void 0)));
	return hits.length ? Object.assign({}, ...hits) : void 0;
}
/** Restore Linked Value: drops the typed text, keeping the label's format and position. */
function restoreLabel(state, series, category) {
	const labels = (state.labels ?? []).map((o) => o.category === category && o.series === series ? {
		...o,
		text: void 0
	} : o).filter((o) => Object.entries(o).some(([k, v]) => v !== void 0 && k !== "series" && k !== "category"));
	return {
		...state,
		labels
	};
}
/** Sets or replaces one label's override. */
function setLabel(state, o) {
	const rest = (state.labels ?? []).filter((x) => !(x.category === o.category && x.series === o.series));
	const prev = findOverride(state.labels, o.series, o.category);
	return {
		...state,
		labels: [...rest, {
			...prev,
			...o
		}]
	};
}
/** A label's override applied to its spec: hidden labels are left out, a moved label is fixed (on a leader if asked). */
function withOverride(spec, o) {
	if (o?.hidden) return [];
	const first = spec.candidates[0];
	if (!first || !(o?.dx || o?.dy)) return [spec];
	const box = {
		...first.box,
		left: first.box.left + (o.dx ?? 0),
		top: first.box.top + (o.dy ?? 0)
	};
	const leader = o.leader ? [centre(first.box), nearestIn(box, centre(first.box))] : void 0;
	return [{
		...spec,
		fixed: {
			...first,
			box,
			leader,
			onOwn: true
		}
	}];
}
// src/core/components/column-state.ts
/** A reference line across the plot at `value`. */
var ValueLine = strictObject({
	value: number(),
	label: string().optional(),
	color: string().optional()
});
var ReferenceLine = ValueLine.extend({
	axis: _enum(["primary", "secondary"]).optional(),
	extend: boolean().optional()
});
var AverageLine = strictObject({
	series: string().min(1).optional(),
	weightBy: string().min(1).optional(),
	label: string().optional(),
	color: string().optional()
});
var Callout = strictObject({
	category: string().regex(/\S/),
	series: string().regex(/\S/),
	text: string().regex(/\S/),
	color: string().optional()
});
/** A value-axis break: values from `from` to `to` share a short gap, so an outlier stays on the plot. */
var ValueBreak = strictObject({
	from: number(),
	to: number(),
	style: _enum(["straight", "wiggle"]).optional()
});
var MarkerShape = _enum([
	"none",
	"circle",
	"square",
	"diamond",
	"triangle"
]);
var LineStyle = _enum([
	"solid",
	"dash",
	"none"
]);
var PointLabels = _enum([
	"none",
	"all",
	"last"
]);
var UnitFormat = strictObject({
	prefix: string().optional(),
	suffix: string().optional(),
	decimals: number().optional()
});
/** A datasheet series, drawn as columns or as a line. */
var SeriesSpec = strictObject({
	name: string().regex(/\S/),
	color: string(),
	/** A net line draws a level across each column; it does not stack. */
	/** A table series leaves the chart for a row of the data table under the category axis. */
	type: _enum([
		"column",
		"line",
		"net",
		"table"
	]).optional(),
	/** How a net line's levels join: not at all, by diagonal connectors, or as a step line. */
	netJoin: _enum([
		"none",
		"connectors",
		"step"
	]).optional(),
	/** A line on the secondary axis gets its own scale, shown on the right. */
	axis: _enum(["primary", "secondary"]).optional(),
	marker: MarkerShape.optional(),
	smooth: boolean().optional(),
	lineStyle: LineStyle.optional(),
	labels: PointLabels.optional(),
	/** A data table row's own number format; the chart's by default. */
	unit: UnitFormat.optional()
});
/** Error bars: at each category, a bar that spans two series' points (football field charts). */
var ErrorBarSpec = strictObject({
	from: string(),
	to: string(),
	color: string().optional(),
	weight: number().optional(),
	/** False draws a plain dumbbell connector and keeps both series in the legend. */
	caps: boolean().optional()
});
var StackedColumnCategory = strictObject({
	label: string().regex(/\S/),
	/** A null is a blank cell: no column segment, and a gap in a line. */
	values: array(number().nullable()),
	/** The 100%= cell: the absolute value a 100% column's full height stands for. */
	hundred: number().optional()
});
var CagrArrowSpec = strictObject({
	from: string(),
	to: string(),
	caption: string().optional(),
	/** In a clustered chart, the series whose bars the arrow joins (default: the first). */
	series: string().optional(),
	/** Series CAGR: each stacked series' own CAGR right of the last column. */
	seriesLabels: boolean().optional(),
	/**
	* The time from `from` to `to` in years, for a rate per year whatever the category labels. By default the rate
	* is per year when both labels are periods (2024, FY24, 2030E, Q1-24, 1Q24, H1 2024, Jan-24, 2024-01; Q3 or Mar
	* without a year count one period per category), and otherwise per category step, captioned "per period", not "p.a.".
	*/
	years: number().positive().optional()
});
var LevelDiffArrowSpec = strictObject({
	from: string(),
	to: string(),
	mode: _enum(["percent", "delta"]),
	caption: string().optional(),
	/** In a clustered chart, the series whose bars the arrow joins (default: the first). */
	series: string().optional()
});
/** The column chart family: one datasheet, drawn stacked, 100% stacked or clustered. */
var ChartLayout = _enum([
	"stacked",
	"100%",
	"clustered"
]);
/** A bar chart is a column chart turned on its side: categories run down, values run right. */
var ChartOrientation = _enum(["column", "bar"]);
/** The order of segments within a stack (or bars within a cluster). */
var SegmentOrder = _enum(["sheet", "reverse"]);
/** The order of categories along the axis; the extent orders sort by each category's total. */
var CategoryOrder = _enum([
	"sheet",
	"reverse",
	"descending",
	"ascending"
]);
var StackedColumnState = strictObject({
	widthPt: number(),
	heightPt: number(),
	/** Label font size in points (14 by default). */
	fontSize: number().optional(),
	/** Draw the stacked or 100% layout as areas: one point per category, from the plot's left edge to its right. */
	area: boolean().optional(),
	orientation: ChartOrientation.optional(),
	layout: ChartLayout.optional(),
	/** Legacy switch for the 100% layout; `layout` wins when both are set. */
	normalized100: boolean().optional(),
	/** The datasheet has a 100%= row under the categories. */
	baseRow: boolean().optional(),
	/** The datasheet runs categories down column A (Transpose Rows and Columns). */
	transposed: boolean().optional(),
	segmentOrder: SegmentOrder.optional(),
	categoryOrder: CategoryOrder.optional(),
	/** What to display inside each segment: share %, raw value, both, or none. */
	segmentLabels: _enum([
		"percent",
		"value",
		"both",
		"none"
	]).optional(),
	/** Whether to show bold totals past each stack (default true for stacked, false otherwise). */
	showTotals: boolean().optional(),
	/** Draw thin connecting lines between adjacent matching series segments. */
	showConnectors: boolean().optional(),
	/** Legend placement; `series` labels each series beside the last column. */
	legendPosition: _enum([
		"top",
		"bottom",
		"right",
		"series",
		"none"
	]).optional(),
	legendLayout: _enum(["row", "grid2"]).optional(),
	/** Gap width percentage between columns (25..250, default 75). */
	gapWidth: number().optional(),
	unitPrefix: string().optional(),
	unitSuffix: string().optional(),
	/** Decimals of every label; by default those of the most precise value, at most 2. */
	decimals: number().optional(),
	/** Each series is drawn as columns (stacked or clustered) or as a line; all lines makes a line chart. */
	series: array(SeriesSpec),
	columns: array(StackedColumnCategory),
	errorBars: array(ErrorBarSpec).optional(),
	/** Show the primary value axis (default: only when no series is drawn as columns). */
	valueAxis: boolean().optional(),
	/** Where the primary value axis starts; a chart with columns always starts at 0. */
	axisMin: number().optional(),
	/** Where the primary value axis ends at least (a dragged axis end, or Same Scale); data above it still fits. */
	axisMax: number().optional(),
	/** Light horizontal rules at the value axis ticks, behind the bars (Add Gridlines). */
	gridlines: boolean().optional(),
	/** A 100% column chart's "← 100%" arrow right of its last column (shown by default; false hides it). */
	hundredMarker: boolean().optional(),
	/** The value axis title, usually its unit, over the axis labels of a column chart. */
	axisTitle: string().optional(),
	/** Tick labels on the opposite side: "end" puts a column chart's value axis right of the plot. */
	axisSide: _enum(["start", "end"]).optional(),
	/** Number format of the secondary axis and the labels of its lines. */
	secondaryUnit: UnitFormat.optional(),
	/** Set false to drop the secondary axis: its lines rejoin the primary axis (a 100% chart's float above). */
	secondaryAxis: boolean().optional(),
	/** Where the secondary (right) value axis starts, as axisMin for the primary; automatic when left out. */
	secondaryAxisMin: number().optional(),
	/** Where the secondary value axis ends at least, as axisMax for the primary; data above it still fits. */
	secondaryAxisMax: number().optional(),
	cagrArrows: array(CagrArrowSpec),
	diffArrows: array(LevelDiffArrowSpec),
	valueLine: ReferenceLine.nullable().optional(),
	averageLines: array(AverageLine).optional(),
	/** Strictly increasing ISO dates projected by elapsed time on a line chart. */
	dateAxis: boolean().optional(),
	referenceLines: array(ReferenceLine).optional(),
	callouts: array(Callout).optional(),
	/** Value axis break: the range from..to is cut out of every bar that crosses it (not in 100% charts). */
	valueBreak: ValueBreak.nullable().optional(),
	/** Interpolate: a line runs straight across a blank cell instead of breaking. */
	interpolate: boolean().optional(),
	/** Logarithmic value axis; a stack of several series stays linear. */
	logScale: boolean().optional(),
	/** Category axis breaks: a `//` mark on the baseline just before each named column. */
	categoryBreaks: array(string()).optional(),
	/** Per-label edits: typed text, removed labels, one cell's format, moved labels; series "total" names a total. */
	labels: array(LabelOverride).optional(),
	/** Turn the category labels to run up (270) or down (90). */
	categoryLabelAngle: literal([
		0,
		90,
		270
	]).optional(),
	/** The value axis tick interval (a dragged tick spacing). */
	majorUnit: number().positive().optional(),
	/** Set false to draw the value axis without tick marks. */
	tickMarks: boolean().optional(),
	datasheet: Datasheet.optional()
});
/** The stacked area chart: series named beside the last point, a value axis, no labels in the areas. */
var DEFAULT_AREA_CHART = {
	widthPt: 864,
	heightPt: 392,
	area: true,
	legendPosition: "series",
	valueAxis: true,
	unitPrefix: "$",
	unitSuffix: "bn",
	decimals: 0,
	series: [
		{
			name: "Retail",
			color: "#1E3A5F"
		},
		{
			name: "Wholesale",
			color: "#2E6E9E"
		},
		{
			name: "Online",
			color: "#7DB3D8"
		},
		{
			name: "Licensing",
			color: "#CBD5E1"
		}
	],
	columns: [
		{
			label: "2018",
			values: [
				42,
				18,
				9,
				4
			]
		},
		{
			label: "2019",
			values: [
				44,
				19,
				12,
				4
			]
		},
		{
			label: "2020",
			values: [
				36,
				17,
				21,
				5
			]
		},
		{
			label: "2021",
			values: [
				38,
				18,
				27,
				5
			]
		},
		{
			label: "2022",
			values: [
				40,
				19,
				31,
				6
			]
		},
		{
			label: "2023",
			values: [
				41,
				20,
				36,
				6
			]
		},
		{
			label: "2024",
			values: [
				42,
				20,
				41,
				7
			]
		},
		{
			label: "2025E",
			values: [
				43,
				21,
				47,
				7
			]
		}
	],
	cagrArrows: [],
	diffArrows: []
};
/** The same data as shares, on a percent axis; a series' labels come from its own `labels`. */
var DEFAULT_AREA_100_CHART = {
	...DEFAULT_AREA_CHART,
	layout: "100%",
	segmentLabels: "none"
};
/** A consulting-grade default: stacked AuM evolution with CAGR and difference arrows. */
var DEFAULT_STACKED_COLUMN = {
	widthPt: 864,
	heightPt: 392,
	segmentLabels: "percent",
	showTotals: true,
	showConnectors: false,
	legendLayout: "grid2",
	gapWidth: 75,
	unitPrefix: "€",
	unitSuffix: "tn",
	decimals: 1,
	series: [
		{
			name: "Open-end investment funds",
			color: "#E06666"
		},
		{
			name: "Closed-end investment funds",
			color: "#D1D5DB"
		},
		{
			name: "Individual ptf mgmt – institutional",
			color: "#4B5563"
		},
		{
			name: "Individual ptf mgmt – retail",
			color: "#A61C1C"
		}
	],
	columns: [
		{
			label: "2019",
			values: [
				1.06,
				.07,
				1.03,
				.14
			]
		},
		{
			label: "2020",
			values: [
				1.13,
				.07,
				1.08,
				.12
			]
		},
		{
			label: "2021",
			values: [
				1.27,
				.08,
				1.09,
				.16
			]
		},
		{
			label: "2022",
			values: [
				1.08,
				.09,
				.9,
				.15
			]
		},
		{
			label: "2023",
			values: [
				1.13,
				.09,
				.92,
				.16
			]
		},
		{
			label: "2024",
			values: [
				1.28,
				.08,
				1,
				.15
			]
		}
	],
	cagrArrows: [{
		from: "2019",
		to: "2024",
		caption: "CAGR"
	}],
	diffArrows: [{
		from: "2023",
		to: "2024",
		mode: "percent",
		caption: "Delta"
	}],
	valueLine: null
};
/** A clustered column chart: three regions side by side over four years. */
var DEFAULT_CLUSTERED_COLUMN = {
	widthPt: 864,
	heightPt: 392,
	layout: "clustered",
	segmentLabels: "value",
	showTotals: false,
	legendPosition: "right",
	legendLayout: "row",
	gapWidth: 60,
	unitPrefix: "€",
	unitSuffix: "m",
	decimals: 0,
	series: [
		{
			name: "Italy",
			color: "#A61C1C"
		},
		{
			name: "Spain",
			color: "#E06666"
		},
		{
			name: "France",
			color: "#9CA3AF"
		}
	],
	columns: [
		{
			label: "2021",
			values: [
				182,
				121,
				96
			]
		},
		{
			label: "2022",
			values: [
				196,
				130,
				101
			]
		},
		{
			label: "2023",
			values: [
				214,
				138,
				99
			]
		},
		{
			label: "2024",
			values: [
				241,
				152,
				104
			]
		}
	],
	cagrArrows: [{
		from: "2021",
		to: "2024",
		caption: "CAGR Italy",
		series: "Italy"
	}],
	diffArrows: [],
	valueLine: null
};
/** A ranked bar chart: the leading players sorted by assets, as on a competitive-arena slide. */
var DEFAULT_STACKED_BAR = {
	widthPt: 864,
	heightPt: 392,
	orientation: "bar",
	layout: "stacked",
	categoryOrder: "descending",
	segmentLabels: "value",
	showTotals: true,
	legendPosition: "series",
	legendLayout: "row",
	gapWidth: 50,
	unitPrefix: "€",
	unitSuffix: "bn",
	decimals: 0,
	series: [{
		name: "Retail",
		color: "#A61C1C"
	}, {
		name: "Institutional",
		color: "#D1D5DB"
	}],
	columns: [
		{
			label: "Intesa Sanpaolo",
			values: [128, 62]
		},
		{
			label: "Generali",
			values: [96, 74]
		},
		{
			label: "Amundi",
			values: [71, 38]
		},
		{
			label: "Mediolanum",
			values: [64, 12]
		},
		{
			label: "Fineco",
			values: [41, 9]
		},
		{
			label: "Poste Italiane",
			values: [33, 6]
		},
		{
			label: "Others",
			values: [55, 21]
		}
	],
	cagrArrows: [],
	diffArrows: [],
	valueLine: null
};
/** A line chart: two price curves, named at their last point, on a value axis. */
var DEFAULT_LINE_CHART = {
	widthPt: 864,
	heightPt: 392,
	legendPosition: "series",
	unitPrefix: "€",
	unitSuffix: "",
	decimals: 0,
	series: [{
		name: "Baseload",
		color: "#A61C1C",
		type: "line",
		marker: "circle",
		labels: "last"
	}, {
		name: "Wind capture",
		color: "#9CA3AF",
		type: "line",
		marker: "circle",
		labels: "last"
	}],
	columns: [
		{
			label: "2015",
			values: [32, 29]
		},
		{
			label: "2016",
			values: [29, 26]
		},
		{
			label: "2017",
			values: [34, 31]
		},
		{
			label: "2018",
			values: [44, 40]
		},
		{
			label: "2019",
			values: [38, 33]
		},
		{
			label: "2020",
			values: [30, 25]
		},
		{
			label: "2021",
			values: [97, 80]
		},
		{
			label: "2022",
			values: [235, 190]
		},
		{
			label: "2023",
			values: [95, 75]
		},
		{
			label: "2024",
			values: [78, 58]
		}
	],
	cagrArrows: [],
	diffArrows: [],
	valueLine: null
};
/** A combination chart: stacked revenue columns with the EBITDA margin as a line on a secondary axis. */
var DEFAULT_COMBO_CHART = {
	widthPt: 864,
	heightPt: 392,
	layout: "stacked",
	segmentLabels: "value",
	showTotals: true,
	legendPosition: "right",
	legendLayout: "row",
	gapWidth: 60,
	unitPrefix: "€",
	unitSuffix: "m",
	decimals: 0,
	secondaryUnit: {
		suffix: "%",
		decimals: 0
	},
	series: [
		{
			name: "Onshore",
			color: "#A61C1C"
		},
		{
			name: "Offshore",
			color: "#E06666"
		},
		{
			name: "EBITDA margin",
			color: "#334155",
			type: "line",
			axis: "secondary",
			marker: "circle",
			labels: "all"
		}
	],
	columns: [
		{
			label: "2020",
			values: [
				410,
				120,
				38
			]
		},
		{
			label: "2021",
			values: [
				455,
				160,
				41
			]
		},
		{
			label: "2022",
			values: [
				520,
				210,
				44
			]
		},
		{
			label: "2023",
			values: [
				610,
				260,
				43
			]
		},
		{
			label: "2024",
			values: [
				660,
				330,
				46
			]
		},
		{
			label: "2025",
			values: [
				720,
				410,
				48
			]
		}
	],
	cagrArrows: [],
	diffArrows: [],
	valueLine: null
};
/** A football field: a profile chart whose error bars span each method's low and high value. */
var DEFAULT_FOOTBALL_FIELD = {
	widthPt: 864,
	heightPt: 392,
	orientation: "bar",
	legendPosition: "none",
	unitPrefix: "€",
	unitSuffix: "",
	decimals: 0,
	axisMin: 20,
	series: [{
		name: "Low",
		color: "#A61C1C",
		type: "line",
		lineStyle: "none",
		labels: "all"
	}, {
		name: "High",
		color: "#A61C1C",
		type: "line",
		lineStyle: "none",
		labels: "all"
	}],
	columns: [
		{
			label: "52-week trading range",
			values: [31, 47]
		},
		{
			label: "Analyst price targets",
			values: [38, 55]
		},
		{
			label: "Trading comparables",
			values: [35, 49]
		},
		{
			label: "Precedent transactions",
			values: [44, 61]
		},
		{
			label: "DCF (WACC 7–9%)",
			values: [40, 58]
		},
		{
			label: "LBO (IRR 20–25%)",
			values: [33, 45]
		}
	],
	errorBars: [{
		from: "Low",
		to: "High",
		weight: 16,
		color: "#A61C1C"
	}],
	cagrArrows: [],
	diffArrows: [],
	valueLine: {
		value: 42,
		label: "Current €42",
		color: "#334155"
	}
};
var layoutOf = (s) => {
	const l = s.layout ?? (s.normalized100 ? "100%" : "stacked");
	return s.area && l === "clustered" ? "stacked" : l;
};
/** The sheet's categories in display order: sheet, reverse, or sorted by total (ties keep sheet order). */
function orderedColumns(state) {
	const order = state.categoryOrder ?? "sheet";
	const cols = [...state.columns];
	if (order === "reverse") return cols.reverse();
	if (order === "sheet") return cols;
	const total = (c) => c.values.reduce((a, v) => a + Math.max(0, v ?? 0), 0);
	const sign = order === "descending" ? -1 : 1;
	return cols.map((c, i) => ({
		c,
		i,
		t: total(c)
	})).sort((a, b) => sign * (a.t - b.t) || a.i - b.i).map((x) => x.c);
}
// src/core/components/bubble.ts
var BubblePoint = strictObject({
	label: string(),
	x: number(),
	y: number(),
	/**
	* What the bubble's area stands for; required, above 0, on a bubble chart. A scatter draws equal markers and may
	* leave it out (its trendline then weights every point alike).
	*/
	size: number().optional(),
	/** Group name mapped to a series color. */
	group: string()
});
/** A partition end inside the plot: an [x, y] value pair, or a point's label so the end follows that point. */
var PartitionEnd = union([tuple([number(), number()]), string()]);
var ValuePair = tuple([number(), number()]);
/** A line across the plot (y values at its left and right ends, or x values at its bottom and top), or between two ends. */
var Partition = union([
	strictObject({ y: ValuePair }),
	strictObject({ x: ValuePair }),
	strictObject({
		from: PartitionEnd,
		to: PartitionEnd
	})
]);
var QuadrantLabels = strictObject({
	topLeft: string().optional(),
	topRight: string().optional(),
	bottomLeft: string().optional(),
	bottomRight: string().optional()
});
var BubbleMatrixState = strictObject({
	/** What a bubble's size scales: its area (default) or its diameter. */
	sizeMeasure: _enum(["area", "diameter"]).optional(),
	/** Labels of points drawn in front of the others. */
	front: array(string()).optional(),
	/** Group names left out of the legend. */
	legendHidden: array(string()).optional(),
	/** Label font size in points (14 by default). */
	fontSize: number().optional(),
	widthPt: number(),
	heightPt: number(),
	xAxisTitle: string(),
	yAxisTitle: string(),
	xPrefix: string().optional(),
	xSuffix: string().optional(),
	yPrefix: string().optional(),
	ySuffix: string().optional(),
	sizePrefix: string().optional(),
	sizeSuffix: string().optional(),
	/** What bubble area stands for, shown in the size legend (e.g. "ARR ($M)"). */
	sizeTitle: string().optional(),
	/** The size legend's sample value, drawn to scale; null hides it (defaults to a round value near the largest). */
	sizeLegend: number().nullable().optional(),
	/** Optional explicit quadrant split thresholds (defaults to midpoint of data). */
	xSplit: number().optional(),
	ySplit: number().optional(),
	quadrants: QuadrantLabels.optional(),
	/** Partition lines across the plot, each tilted by its two end values. */
	partitions: array(Partition).optional(),
	/** "scatter": a scatter chart, equal markers with a shape per group and no size key. */
	kind: _enum(["bubble", "scatter"]).optional(),
	/** A logarithmic scale per axis: decades evenly spaced, points at or below 0 hidden. */
	xLog: boolean().optional(),
	yLog: boolean().optional(),
	/** Gridlines: light rules across the plot at the value (horizontal) or x (vertical) ticks. */
	gridlines: _enum([
		"horizontal",
		"vertical",
		"both"
	]).optional(),
	/** The side the value-axis tick labels stand on, left by default. */
	yLabelSide: _enum(["left", "right"]).optional(),
	/** Fixed value-axis ends; one left out stays automatic, and dropping both fits the scale to the data. */
	yMin: number().optional(),
	yMax: number().optional(),
	/** Fixed x-axis ends, as yMin and yMax: one left out stays automatic, and dropping both fits the scale to the data. */
	xMin: number().optional(),
	xMax: number().optional(),
	/** A value-axis break: values from `from` to `to` share a short gap, so an outlier stays on the plot. */
	yBreak: strictObject({
		from: number(),
		to: number()
	}).optional(),
	/** Draws a trendline: least squares with each point weighted by its bubble size. */
	trendline: boolean().optional(),
	/** Bubble size as a percent of Office's default (87 by default). */
	bubbleScale: number().optional(),
	/** The series legend; shown by default only when there is more than one group. */
	legend: boolean().optional(),
	groups: array(strictObject({
		name: string(),
		color: string(),
		marker: MarkerShape.exclude(["none"]).optional()
	})),
	points: array(BubblePoint),
	datasheet: Datasheet.optional()
});
var DEFAULT_BUBBLE_MATRIX = {
	widthPt: 864,
	heightPt: 392,
	xAxisTitle: "Relative Market Share (x)",
	yAxisTitle: "Annual Market Growth (%)",
	xSuffix: "x",
	ySuffix: "%",
	sizePrefix: "$",
	sizeSuffix: "M",
	sizeTitle: "ARR ($M)",
	xSplit: 1,
	ySplit: 15,
	quadrants: {
		topLeft: "Question Marks",
		topRight: "Stars",
		bottomLeft: "Dogs",
		bottomRight: "Cash Cows"
	},
	groups: [
		{
			name: "AI & Data",
			color: "#1F5FD6"
		},
		{
			name: "Core Cloud",
			color: "#8DB8F2"
		},
		{
			name: "Legacy On-Prem",
			color: "#D0D0D0"
		}
	],
	points: [
		{
			label: "AI Copilot",
			x: 1.45,
			y: 34,
			size: 180,
			group: "AI & Data"
		},
		{
			label: "Data Mesh",
			x: .62,
			y: 28,
			size: 95,
			group: "AI & Data"
		},
		{
			label: "Core ERP",
			x: 1.72,
			y: 8,
			size: 320,
			group: "Core Cloud"
		},
		{
			label: "Cloud CRM",
			x: 1.25,
			y: 19,
			size: 210,
			group: "Core Cloud"
		},
		{
			label: "Workflow",
			x: .85,
			y: 18,
			size: 70,
			group: "Core Cloud"
		},
		{
			label: "On-Prem DB",
			x: .48,
			y: 4,
			size: 140,
			group: "Legacy On-Prem"
		}
	]
};
/** A scatter chart: price against margin for a peer set, two groups. */
var DEFAULT_SCATTER = {
	kind: "scatter",
	widthPt: 864,
	heightPt: 392,
	xAxisTitle: "Price index (market = 100)",
	yAxisTitle: "EBIT margin (%)",
	ySuffix: "%",
	trendline: true,
	groups: [{
		name: "Premium players",
		color: "#A61C1C"
	}, {
		name: "Value players",
		color: "#4B5563"
	}],
	points: [
		{
			label: "Northwind",
			x: 128,
			y: 18,
			group: "Premium players"
		},
		{
			label: "Contoso",
			x: 121,
			y: 15,
			group: "Premium players"
		},
		{
			label: "Fabrikam",
			x: 112,
			y: 14,
			group: "Premium players"
		},
		{
			label: "Litware",
			x: 106,
			y: 9,
			group: "Premium players"
		},
		{
			label: "Tailspin",
			x: 97,
			y: 8,
			group: "Value players"
		},
		{
			label: "Adatum",
			x: 92,
			y: 6,
			group: "Value players"
		},
		{
			label: "Proseware",
			x: 86,
			y: 4,
			group: "Value players"
		},
		{
			label: "Woodgrove",
			x: 81,
			y: 5,
			group: "Value players"
		}
	]
};
var isScatter = (state) => state.kind === "scatter";
var SHAPES = [
	"circle",
	"square",
	"diamond",
	"triangle"
];
var NATIVE = {
	circle: "Circle",
	square: "Square",
	diamond: "Diamond",
	triangle: "Triangle"
};
/** A scatter group's marker: its own, else the next shape in the cycle. */
var markerOf = (state, gi) => state.groups[gi]?.marker ?? SHAPES[gi % SHAPES.length];
var showsLegend$1 = (state) => state.legend ?? state.groups.length > 1;
var scaleOf = (state) => Math.max(0, Math.min(OFFICE.bubbleScaleMax, state.bubbleScale ?? OFFICE.bubbleScale));
var pointKey = (i) => `point:${i}`;
/** A point's size; a scatter point without one counts as 1. */
var sizeOf = (p) => p.size ?? 1;
/** Size-weighted least-squares fit of y on x, for the bubble trendline. */
function weightedFit(points) {
	const w = (p) => Math.max(0, sizeOf(p));
	const sw = points.reduce((s, p) => s + w(p), 0);
	if (sw <= 0) return null;
	const mx = points.reduce((s, p) => s + w(p) * p.x, 0) / sw;
	const my = points.reduce((s, p) => s + w(p) * p.y, 0) / sw;
	const sxx = points.reduce((s, p) => s + w(p) * (p.x - mx) ** 2, 0);
	const sxy = points.reduce((s, p) => s + w(p) * (p.x - mx) * (p.y - my), 0);
	if (sxx === 0) return null;
	return {
		slope: sxy / sxx,
		intercept: my - sxy / sxx * mx
	};
}
/** Series in drawing order: big bubbles behind small ones, and the points named in `front` last. */
function drawGroups(state) {
	const front = new Set(state.front ?? []);
	const rank = (p) => front.has(p.label) ? 1 : 0;
	return state.groups.map((grp, gi) => ({
		...grp,
		gi,
		pts: state.points.map((p, i) => ({
			p,
			i
		})).filter(({ p }) => p.group === grp.name).sort((a, b) => rank(a.p) - rank(b.p) || sizeOf(b.p) - sizeOf(a.p))
	})).filter((grp) => grp.pts.length > 0).sort((a, b) => Math.max(...a.pts.map((x) => rank(x.p))) - Math.max(...b.pts.map((x) => rank(x.p))) || sizeOf(b.pts[0].p) - sizeOf(a.pts[0].p));
}
/** The points in the order PowerPoint paints them; the last is in front. */
function bubbleDrawOrder(state) {
	return drawGroups(state).flatMap((grp) => grp.pts.map((x) => x.p));
}
/** A partition's ends on the plot, clipped to it; null when it misses. */
function partitionEnds(part, plot, x, y, points = []) {
	const at = (end) => {
		const p = typeof end === "string" ? points.find((q) => q.label === end) : null;
		const [vx, vy] = p ? [p.x, p.y] : Array.isArray(end) ? end : [NaN, NaN];
		return {
			x: x(vx),
			y: y(vy)
		};
	};
	return clipSegment("from" in part ? [at(part.from), at(part.to)] : "y" in part ? [{
		x: plot.left,
		y: y(part.y[0])
	}, {
		x: right(plot),
		y: y(part.y[1])
	}] : [{
		x: x(part.x[0]),
		y: bottom(plot)
	}, {
		x: x(part.x[1]),
		y: plot.top
	}], plot);
}
/** Scales for a plot: each axis holds every bubble whole, ticks spaced by their measured labels. */
function axesFor(state, plot, fs) {
	const pts = state.points;
	const maxSize = Math.max(0, ...pts.map((p) => sizeOf(p)));
	const maxR = isScatter(state) ? OFFICE.markerSize / 2 : Math.min(plot.width, plot.height) * OFFICE.bubbleDiameter * scaleOf(state) / 100 / 2;
	const radius = (size) => {
		if (isScatter(state)) return maxR;
		const k = maxSize > 0 ? Math.max(0, size) / maxSize : 0;
		return maxR * (state.sizeMeasure === "diameter" ? k : Math.sqrt(k));
	};
	const reach = pts.map((p) => radius(sizeOf(p)));
	const space = em(fs, SPACE.tickSpace);
	const one = (data, len, isLog, label, opts = {}) => {
		const vs = data.length ? data : [0, 1];
		const own = isLog ? Math.log10 : (v) => v;
		const make = (lo, hi, n) => isLog ? log(10 ** lo, 10 ** hi, opts) : opts.brk ? broken(lo, hi, opts.brk, n, len, em(fs, SPACE.breakGap)) : linear(lo, hi, n, {
			zero: Math.min(...vs) >= 0,
			min: opts.min,
			max: opts.max
		});
		const ticked = (lo, hi) => fitTicks((n) => make(lo, hi, n), len, label, space);
		let [lo, hi] = [Math.min(...vs.map(own)), Math.max(...vs.map(own))];
		let d = ticked(lo, hi);
		for (let round = 0; round < 32; round++) {
			const [t0, t1] = [d.t(d.min), d.t(d.max)];
			const unit = (t1 - t0) / len;
			const under = t0 - Math.min(...vs.map((v, i) => d.t(v) - (reach[i] ?? 0) * unit));
			const over = Math.max(...vs.map((v, i) => d.t(v) + (reach[i] ?? 0) * unit)) - t1;
			if (under <= 1e-9 && over <= 1e-9) break;
			lo = Math.min(lo, own(d.min) - Math.max(0, under));
			hi = Math.max(hi, own(d.max) + Math.max(0, over));
			d = ticked(lo, hi);
		}
		return d;
	};
	const xd = one(pts.map((p) => p.x), plot.width, state.xLog, (d) => Math.max(...d.ticks.map((v) => lineWidth(tick(state, "x", v, d), { size: fs }))), {
		min: state.xMin,
		max: state.xMax
	});
	const yd = one(pts.map((p) => p.y), plot.height, state.yLog, () => lineHeight(fs), {
		min: state.yMin,
		max: state.yMax,
		brk: state.yLog ? void 0 : state.yBreak
	});
	return {
		x: scale(xd, plot.left, right(plot)),
		y: scale(yd, bottom(plot), plot.top),
		radius
	};
}
var tick = (state, axis, v, d) => axis === "x" ? fmtVal(v, state.xPrefix ?? "", state.xSuffix ?? "", d.decimals) : fmtVal(v, state.yPrefix ?? "", state.ySuffix ?? "", d.decimals);
/** The legend column: series names, then the size key (one bubble to scale, its value beside it, the title under). */
function legendColumn(state, fs, maxWidth) {
	const items = showsLegend$1(state) ? state.groups.flatMap((g, gi) => state.legendHidden?.includes(g.name) ? [] : [{
		text: g.name,
		color: g.color,
		swatch: isScatter(state) ? markerOf(state, gi) : "circle"
	}]) : [];
	const series = legend(items, fs, maxWidth);
	const gap = em(fs, SPACE.gap);
	const pad = em(fs, SPACE.pad);
	const keyText = (v) => fmtVal(v, state.sizePrefix ?? "", state.sizeSuffix ?? "");
	const maxSize = Math.max(0, ...state.points.map((p) => sizeOf(p)));
	const keyed = !isScatter(state) && (state.sizeLegend != null || !!state.sizeTitle);
	const key = (radius) => {
		let sample = state.sizeLegend === void 0 ? niceFloor(maxSize) : state.sizeLegend;
		if (!keyed || sample === null || !(sample > 0)) return null;
		const widthOf = (v) => 2 * radius(v) + pad + lineWidth(keyText(v), { size: fs });
		while (state.sizeLegend === void 0 && widthOf(sample) > maxWidth && niceFloor(sample, true) < sample) sample = niceFloor(sample, true);
		const r = radius(sample);
		const value = measure(keyText(sample), { size: fs });
		const title = state.sizeTitle ? measure(state.sizeTitle, { size: fs }, maxWidth) : null;
		const height = Math.max(2 * r, value.height) + (title ? pad + title.height : 0);
		return {
			sample,
			r,
			value,
			title,
			height,
			width: Math.max(widthOf(sample), title?.width ?? 0)
		};
	};
	const size = (radius) => {
		const k = key(radius);
		return {
			width: Math.max(series.width, k?.width ?? 0),
			height: series.height + (k ? (series.height ? gap : 0) + k.height : 0)
		};
	};
	const marks = (at, radius) => {
		const k = key(radius);
		const out = series.marks(at);
		if (!k) return out;
		const top = at.y + (series.height ? series.height + gap : 0);
		const cy = top + Math.max(2 * k.r, k.value.height) / 2;
		const color = state.groups[0]?.color ?? COLORS.fallback;
		out.push({
			kind: "disc",
			role: "size-key",
			key: "size-key",
			disc: {
				x: at.x + k.r,
				y: cy,
				r: k.r
			},
			fill: color
		});
		out.push(textMark(k.value, {
			x: at.x + 2 * k.r + pad,
			y: cy
		}, 0, .5, {
			color: COLORS.ink,
			align: "left"
		}, "size-key", "size-key"));
		if (k.title) out.push(textMark(k.title, {
			x: at.x,
			y: top + Math.max(2 * k.r, k.value.height) + pad
		}, 0, 0, {
			color: COLORS.ink,
			align: "left"
		}, "size-title", "size-key"));
		return out;
	};
	return {
		size,
		marks,
		shown: items.length > 0 || keyed
	};
}
/** The candidates of a quadrant name: in its corner, sliding along its edge toward the split, on one or two lines. */
function quadrantSpec(text, corner, quad, fs) {
	const pad = em(fs, SPACE.pad);
	const room = quad.width - 2 * pad;
	const candidates = labelShapes(text, {
		size: fs,
		bold: true
	}).filter((m) => m.width <= room && m.height <= quad.height - 2 * pad).flatMap((m) => {
		return sliding({
			box: rectAt(corner.left ? quad.left + pad : right(quad) - pad - m.width, corner.top ? quad.top + pad : bottom(quad) - pad - m.height, m.width, m.height),
			text: m,
			align: corner.left ? "left" : "right",
			cost: em(fs, LABEL_COST.shape * m.rank)
		}, (corner.left ? 1 : -1) * (room - m.width), 0, em(fs, SPACE.gap));
	});
	const m = measure(text, {
		size: fs,
		bold: true
	});
	const home = rectAt(corner.left ? quad.left + pad : right(quad) - pad - m.width, corner.top ? quad.top + pad : bottom(quad) - pad - m.height, m.width, m.height);
	return {
		id: `quadrant:${corner.top ? "t" : "b"}${corner.left ? "l" : "r"}`,
		text,
		role: "quadrant",
		color: COLORS.muted,
		bold: true,
		priority: 1,
		candidates,
		home
	};
}
/** A point's name: inside its bubble when it fits there clear of lines, else beside it or out on a leader. */
function pointSpec$1(p, i, disc, fill, fs, lines) {
	const id = `${pointKey(i)}:${p.label}`;
	const text = balanced(p.label, { size: fs }, lines(id)) ?? measure(p.label, { size: fs });
	const inside = {
		...centred(disc, text),
		color: isDark(fill) ? COLORS.onDark : COLORS.ink
	};
	const candidates = rectInDisc(inside.box, disc) ? [inside] : [];
	return {
		id,
		text: p.label,
		key: pointKey(i),
		color: COLORS.ink,
		candidates,
		point: {
			at: disc,
			text
		}
	};
}
/** A bubble or scatter chart as a scene: framed plot, native bubbles, axes, legend, placed labels. */
function bubbleScene(input) {
	const state = {
		...input,
		points: input.points.filter((p) => (!input.xLog || p.x > 0) && (!input.yLog || p.y > 0))
	};
	const fs = fontSizeOf(state);
	const W = state.widthPt;
	const H = state.heightPt;
	const frame = rectAt(0, 0, W, H);
	const dropped = [];
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const sideMax = W * (1 - SPACE.plotShare) / 2;
	const yRight = state.yLabelSide === "right";
	let cache = null;
	const axesOf = (plot) => {
		if (!cache || JSON.stringify(cache.plot) !== JSON.stringify(plot)) cache = {
			plot,
			axes: axesFor(state, plot, fs)
		};
		return cache.axes;
	};
	const xAxis = axis({
		side: "bottom",
		fontSize: fs,
		scaleFor: (p) => axesOf(p).x,
		format: (v, s) => tick(state, "x", v, s)
	});
	const yAxis = axis({
		side: yRight ? "right" : "left",
		fontSize: fs,
		scaleFor: (p) => axesOf(p).y,
		format: (v, s) => tick(state, "y", v, s)
	});
	const col = legendColumn(state, fs, sideMax);
	const yTitle = state.yAxisTitle ? fit$1(state.yAxisTitle, { size: fs }, W) ?? measure(state.yAxisTitle, { size: fs }) : null;
	const xTitleM = state.xAxisTitle ? measure(state.xAxisTitle, { size: fs }) : null;
	const legendGap = (p) => yRight ? gap : Math.max(gap, xAxis.guide.overhang(p)[1] + clearance(fs).x);
	const titleGap = (p) => Math.max(gap, xAxis.guide.overhang(p)[yRight ? 0 : 1] + clearance(fs).x);
	const legendGuide = {
		side: "right",
		layer: yRight ? 1 : 0,
		size: (p) => col.shown ? legendGap(p) + col.size(axesOf(p).radius).width : 0
	};
	const solve = (beside) => {
		const xTitle = xTitleM && !beside ? fit$1(state.xAxisTitle, { size: fs }, W) ?? xTitleM : xTitleM;
		const guides = [
			legendGuide,
			xAxis.guide,
			yAxis.guide,
			{
				side: "top",
				size: (p) => yTitle ? yTitle.height + pad + (yRight ? 0 : yAxis.guide.overhang(p)[0]) : 0
			},
			beside ? {
				side: yRight ? "left" : "right",
				size: (p) => titleGap(p) + xTitleM.width
			} : {
				side: "bottom",
				layer: 1,
				size: () => xTitle?.height ?? 0
			}
		];
		return {
			docked: dock(frame, guides, pad),
			xTitle
		};
	};
	const besideOk = !!xTitleM && xTitleM.width <= sideMax;
	let { docked, xTitle } = solve(besideOk);
	let beside = besideOk;
	if (beside && !yRight && col.shown) {
		const p = docked.plot;
		if (p.top + col.size(axesOf(p).radius).height + pad > bottom(p) - xTitleM.height / 2) ({docked, xTitle} = solve(beside = false));
	}
	const plot = docked.plot;
	const { x, y, radius } = axesOf(plot);
	const marks = [];
	const grid = {
		color: COLORS.ink,
		weight: STROKE.grid
	};
	const inner = (pos, lo, hi) => pos > lo + STROKE.axis && pos < hi - STROKE.axis;
	if (state.gridlines && state.gridlines !== "vertical") {
		for (const v of y.ticks) if (inner(y.map(v), plot.top, bottom(plot))) marks.push(line$1({
			x: plot.left,
			y: y.map(v)
		}, {
			x: right(plot),
			y: y.map(v)
		}, "grid", grid));
	}
	if (state.gridlines && state.gridlines !== "horizontal") {
		for (const v of x.ticks) if (inner(x.map(v), plot.left, right(plot))) marks.push(line$1({
			x: x.map(v),
			y: plot.top
		}, {
			x: x.map(v),
			y: bottom(plot)
		}, "grid", grid));
	}
	const shown = (v, s) => v !== void 0 && (!s.log || v > 0);
	const sx = shown(state.xSplit, x) ? x.map(state.xSplit) : NaN;
	const sy = shown(state.ySplit, y) ? y.map(state.ySplit) : NaN;
	if (inner(sx, plot.left, right(plot))) marks.push(line$1({
		x: sx,
		y: plot.top
	}, {
		x: sx,
		y: bottom(plot)
	}, "partition"));
	if (inner(sy, plot.top, bottom(plot))) marks.push(line$1({
		x: plot.left,
		y: sy
	}, {
		x: right(plot),
		y: sy
	}, "partition"));
	for (const part of state.partitions ?? []) {
		const seg = partitionEnds(part, plot, x.map, y.map, state.points);
		if (seg) marks.push(line$1(seg[0], seg[1], "partition"));
	}
	if (!y.log && y.min < 0 && y.max > 0) marks.push(line$1({
		x: plot.left,
		y: y.map(0)
	}, {
		x: right(plot),
		y: y.map(0)
	}, "zero"));
	const [tl, bl, tr, br] = [plot.left, right(plot)].flatMap((cx) => [plot.top, bottom(plot)].map((cy) => ({
		x: cx,
		y: cy
	})));
	for (const [a, b] of [
		[tl, tr],
		[tr, br],
		[br, bl],
		[bl, tl]
	]) marks.push({
		...line$1(a, b, "frame"),
		obstacle: "none"
	});
	const yMarks = yAxis.marks(plot);
	const yBoxes = yMarks.flatMap((m) => m.kind === "text" ? [m.box] : []);
	marks.push(...xAxis.marks(plot, yBoxes), ...yMarks);
	if (y.cut) marks.push(...breakMarks(plot.left, y.mapT(y.cut.from + y.cut.gap / 2), em(fs, SPACE.breakGap)));
	const groups = drawGroups(state);
	const discs = state.points.map((p, i) => ({
		x: x.map(p.x),
		y: y.map(p.y),
		r: radius(sizeOf(p))
	}));
	const colorOf = (p) => state.groups.find((g) => g.name === p.group)?.color ?? COLORS.fallback;
	marks.push({
		kind: "native",
		role: "bubbles",
		plot,
		chart: {
			type: "bubble",
			series: groups.map((grp) => ({
				name: grp.name,
				color: grp.color,
				x: grp.pts.map(({ p }) => x.t(p.x)),
				y: grp.pts.map(({ p }) => y.t(p.y)),
				size: grp.pts.map(({ p }) => state.sizeMeasure === "diameter" ? Math.max(0, sizeOf(p)) ** 2 : Math.max(0, sizeOf(p))),
				...isScatter(state) ? { marker: NATIVE[markerOf(state, grp.gi)] } : {}
			})),
			axes: {
				xMin: x.t(x.min),
				xMax: x.t(x.max),
				yMin: y.t(y.min),
				yMax: y.t(y.max),
				bubbleScale: scaleOf(state)
			}
		},
		drawn: groups.flatMap((grp) => grp.pts.map(({ p, i }) => isScatter(state) ? {
			kind: "marker",
			role: "bubble",
			key: pointKey(i),
			at: discs[i],
			shape: markerOf(state, grp.gi),
			size: OFFICE.markerSize,
			color: grp.color
		} : {
			kind: "disc",
			role: "bubble",
			key: pointKey(i),
			disc: discs[i],
			fill: grp.color
		}))
	});
	const fitLine = state.trendline ? weightedFit(state.points.map((p) => ({
		...p,
		x: x.t(p.x),
		y: y.t(p.y),
		size: isScatter(state) ? 1 : sizeOf(p)
	}))) : null;
	if (fitLine) {
		const at = (px) => ({
			x: px,
			y: y.mapT(fitLine.slope * x.invertT(px) + fitLine.intercept)
		});
		const seg = clipSegment([at(plot.left), at(right(plot))], plot);
		if (seg) marks.push({
			...line$1(seg[0], seg[1], "trend", {
				color: COLORS.ink,
				weight: STROKE.trend
			}),
			name: "Trendline"
		});
	}
	if (yTitle) marks.push(textMark(yTitle, {
		x: Math.max(yTitle.width / 2, Math.min(W - yTitle.width / 2, plot.left)),
		y: plot.top - (yRight ? pad : pad + yAxis.guide.overhang(plot)[0])
	}, .5, 1, { color: COLORS.ink }, "axis-title", "y"));
	if (xTitle && beside) marks.push(yRight ? textMark(xTitle, {
		x: plot.left - titleGap(plot),
		y: bottom(plot)
	}, 1, .5, {
		color: COLORS.ink,
		align: "right"
	}, "axis-title", "x") : textMark(xTitle, {
		x: right(plot) + titleGap(plot),
		y: bottom(plot)
	}, 0, .5, {
		color: COLORS.ink,
		align: "left"
	}, "axis-title", "x"));
	else if (xTitle) marks.push(textMark(xTitle, {
		x: Math.min(W, right(plot)),
		y: H
	}, 1, 1, {
		color: COLORS.ink,
		align: "right"
	}, "axis-title", "x"));
	if (col.shown) {
		const slot = docked.slots[0];
		const entries = fitEntries(col.marks({
			x: slot.left + legendGap(plot),
			y: plot.top
		}, radius), frame, "no room in the legend column");
		marks.push(...entries.marks);
		dropped.push(...entries.dropped);
	}
	const bounds = inset(plot, STROKE.axis);
	const q = state.quadrants ?? {};
	const half = (left, top) => {
		const xs = inner(sx, plot.left, right(plot)) ? sx : plot.left + plot.width / 2;
		const ys = inner(sy, plot.top, bottom(plot)) ? sy : plot.top + plot.height / 2;
		return rectAt(left ? plot.left : xs, top ? plot.top : ys, left ? xs - plot.left : right(plot) - xs, top ? ys - plot.top : bottom(plot) - ys);
	};
	const quadrants = [
		[
			"topLeft",
			true,
			true
		],
		[
			"topRight",
			false,
			true
		],
		[
			"bottomLeft",
			true,
			false
		],
		[
			"bottomRight",
			false,
			false
		]
	].flatMap(([k, left, top]) => q[k] ? [quadrantSpec(q[k], {
		left,
		top
	}, inset(half(left, top), STROKE.axis), fs)] : []);
	const placed = placeFitting((size, lines) => [...quadrants, ...state.points.map((p, i) => pointSpec$1(p, i, discs[i], colorOf(p), size, lines))], marks, bounds, fs);
	marks.push(...labelMarks(placed));
	return {
		width: W,
		height: H,
		marks,
		dropped: [...dropped, ...placed.dropped]
	};
}
/** Draws a bubble or scatter chart. */
function renderBubble(slide, state) {
	emit(bubbleScene(state), slide);
}
var bubbleMatrixComponent = {
	type: "reducto.bubble",
	fallback: (state) => chartFallback(state, (slide) => renderBubble(slide, state))
};
// src/core/components/gantt-anchors.ts
/** The item an edge reference names: `row:N:K` (row N, item K, 0 = the row's own) or a task name no other row has. */
function anchorTarget(rows, ref) {
	const cut = ref.lastIndexOf("|");
	const id = cut < 0 ? ref : ref.slice(0, cut);
	const side = cut >= 0 && ref.slice(cut + 1) === "start" ? "start" : "end";
	const m = /^row:(\d+):(\d+)$/.exec(id);
	if (m) {
		const [row, item] = [Number(m[1]), Number(m[2])];
		return itemOf(rows, row, item) ? {
			row,
			item,
			side
		} : void 0;
	}
	const hits = rows.flatMap((r, i) => r.task === id ? [i] : []);
	return hits.length === 1 ? {
		row: hits[0],
		item: 0,
		side
	} : void 0;
}
function itemOf(rows, row, item) {
	const r = rows[row];
	return item === 0 ? r : r?.items?.[item - 1];
}
/** Every anchor reference in the rows that names no item, as `rows[i]...anchor.start` paths with the reference. */
function badAnchors(rows) {
	return rows.flatMap((r, i) => [r, ...r.items ?? []].flatMap((it, k) => ["start", "end"].flatMap((side) => {
		const ref = it.anchor?.[side];
		if (ref === void 0 || anchorTarget(rows, ref)) return [];
		return [`${k === 0 ? `rows[${i}]` : `rows[${i}].items[${k - 1}]`}.anchor.${side} "${ref}"`];
	})));
}
/** Rows with every anchored edge moved to the date of the edge it follows; a cycle keeps its own dates. */
function resolveAnchors(rows) {
	const out = rows.map((r) => ({
		...r,
		...r.items ? { items: r.items.map((i) => ({ ...i })) } : {}
	}));
	const done = /* @__PURE__ */ new Set();
	const dateAt = (ref, seen) => {
		const t = anchorTarget(out, ref);
		const key = t && `${t.row}:${t.item}`;
		if (!t || seen.has(key)) return void 0;
		const it = settle(t.row, t.item, new Set(seen).add(key));
		const ms = parseDay(t.side === "start" ? it.start : it.end ?? it.start);
		return Number.isFinite(ms) ? dayIso(ms) : void 0;
	};
	const settle = (row, item, seen) => {
		const it = itemOf(out, row, item);
		const key = `${row}:${item}`;
		if (done.has(key) || !it.anchor) return it;
		done.add(key);
		const start = it.anchor.start ? dateAt(it.anchor.start, seen) : void 0;
		const end = it.anchor.end ? dateAt(it.anchor.end, seen) : void 0;
		if (start) it.start = start;
		if (it.kind === "milestone") it.end = void 0;
		else if (end) it.end = end;
		return it;
	};
	out.forEach((r, i) => [r, ...r.items ?? []].forEach((_, k) => settle(i, k, /* @__PURE__ */ new Set([`${i}:${k}`]))));
	return out;
}
/** One item on a row's timeline; a row holds one item and may hold more. */
var GanttItem = strictObject({
	kind: _enum([
		"bar",
		"milestone",
		"summary",
		"arrow",
		"bracket",
		"none"
	]),
	/** ISO date `YYYY-MM-DD` (ignored for "none"). */
	start: string(),
	/** ISO date `YYYY-MM-DD` (defaults to `start` for milestones). */
	end: string().optional(),
	/** Optional bar label override (defaults to `task` or formatted date for milestones). */
	barLabel: string().optional(),
	/** Whether the item shows its date or date range: on by default for milestones and brackets. */
	dates: boolean().optional(),
	/** A bracket's look: a square bracket with a pointer (default), or a curly brace. */
	bracketStyle: _enum(["square", "curly"]).optional(),
	/** A bar's look: solid fill (default) or a dashed outline with a white fill. */
	style: _enum(["solid", "dashed"]).optional(),
	/** Optional color override for this item. */
	color: string().optional(),
	/** Edges pinned to another item's edge (`row:N:K|start`, or `Task|end` for a task name no other row has); they follow it. */
	anchor: strictObject({
		start: string().optional(),
		end: string().optional()
	}).optional()
});
var GanttRow = GanttItem.extend({
	/** Workstream / phase group name. Adjacent rows with the same workstream share a header. */
	workstream: string(),
	task: string(),
	/** Further items drawn on the same row, after the row's own item. */
	items: array(GanttItem).optional(),
	/** A thin separator rule under this row (Add Separator). */
	separator: boolean().optional(),
	/** Optional completion fraction `0..1` (drawn as progress fill + Harvey ball). */
	progress: number().min(0).max(1).optional(),
	/** Optional owner / accountable team shown in the right-hand column. */
	owner: string().optional()
});
/** A shaded date range; `bracket` adds a bracket with its dates under the chart, or on the first row with "top". */
var GanttShade = strictObject({
	start: string(),
	end: string(),
	color: string().optional(),
	bracket: union([boolean(), literal("top")]).optional()
});
var GanttScaleUnit = _enum([
	"year",
	"quarter",
	"month",
	"week"
]);
/** First day of a calendar week: Sunday with US week numbers (a US locale) or Monday with ISO weeks. */
var GanttWeekStart = _enum(["sunday", "monday"]);
var GanttState = strictObject({
	widthPt: number(),
	heightPt: number(),
	/** Label font size in points (14 by default). */
	fontSize: number().optional(),
	/** Optional explicit timeline bounds (`YYYY-MM-DD`); auto-derived from rows if omitted. */
	rangeStart: string().optional(),
	rangeEnd: string().optional(),
	/** Optional vertical "Today" reference date (`YYYY-MM-DD`). */
	today: string().optional(),
	/** Dashed date lines over the body; `label` (or true for the date) adds a pointer and caption. */
	dateLines: array(strictObject({
		date: string(),
		label: union([string(), literal(true)]).optional(),
		color: string().optional()
	})).optional(),
	/** The calendar rows, top to bottom, in place of the automatic choice. */
	scale: array(GanttScaleUnit).optional(),
	weekStart: GanttWeekStart.optional(),
	todayLabel: string().optional(),
	/** Show the right-hand Owner column (default true if any row has an owner). */
	showOwner: boolean().optional(),
	/** One Responsible label over several rows, drawn with a vertical bracket; rows named by task. */
	ownerBrackets: array(strictObject({
		from: string(),
		to: string(),
		label: string()
	})).optional(),
	/** Show the right-hand Harvey Ball status column (default true if any row has progress). */
	showHarveyBalls: boolean().optional(),
	accentColor: string(),
	summaryColor: string(),
	milestoneColor: string(),
	rows: array(GanttRow),
	/** Shaded date ranges (holidays, freeze periods) behind every row; ISO dates, end inclusive. */
	shading: array(GanttShade).optional(),
	datasheet: Datasheet.optional()
});
var DEFAULT_GANTT = {
	widthPt: 864,
	heightPt: 392,
	rangeStart: "2026-01-01",
	rangeEnd: "2026-09-30",
	today: "2026-04-15",
	todayLabel: "Today",
	showOwner: true,
	showHarveyBalls: true,
	accentColor: "#000000",
	summaryColor: "#000000",
	milestoneColor: "#000000",
	shading: [{
		start: "2026-08-03",
		end: "2026-08-21"
	}],
	rows: [
		{
			workstream: "1. Discovery & Diligence",
			task: "Commercial & tech diligence",
			kind: "bar",
			start: "2026-01-05",
			end: "2026-02-28",
			progress: 1,
			owner: "Strategy"
		},
		{
			workstream: "1. Discovery & Diligence",
			task: "Investment committee sign-off",
			kind: "milestone",
			start: "2026-03-05",
			progress: 1,
			owner: "IC / CFO"
		},
		{
			workstream: "2. Core Platform Build",
			task: "Data pipeline & API contract",
			kind: "bar",
			start: "2026-02-15",
			end: "2026-05-15",
			dates: true,
			progress: .75,
			owner: "Platform"
		},
		{
			workstream: "2. Core Platform Build",
			task: "Enterprise security & SOC2",
			kind: "arrow",
			start: "2026-04-01",
			end: "2026-06-30",
			progress: .5,
			owner: "SecOps"
		},
		{
			workstream: "2. Core Platform Build",
			task: "Pilot release (3 design partners)",
			kind: "milestone",
			start: "2026-06-20",
			progress: .25,
			owner: "Product"
		},
		{
			workstream: "3. Go-to-Market & Rollout",
			task: "Sales enablement & pricing",
			kind: "bar",
			start: "2026-06-01",
			end: "2026-08-15",
			progress: .25,
			owner: "RevOps"
		},
		{
			workstream: "3. Go-to-Market & Rollout",
			task: "General availability launch",
			kind: "milestone",
			start: "2026-09-10",
			progress: 0,
			owner: "GTM"
		}
	]
};
/**
* The date captions of a chart: day and abbreviated month name in its `locale` ("1 Mar", "Mar 1"), with the year
* only when the timeline spans more than one.
*/
function dateCaption(state) {
	const [lo, hi] = spanOf(state);
	const withYear = new Date(lo).getUTCFullYear() !== new Date(hi - DAY_MS).getUTCFullYear();
	return (ms) => fmtDay(ms, state.locale, withYear);
}
/** The process arrow fill. */
var PROCESS = "#467886";
var ITEM_KEY = (n, k) => `row:${n}:${k}`;
/** Rows as drawn: a bold title row whenever the workstream changes, then the task rows. */
function linesOf(rows) {
	let last = "";
	return rows.flatMap((row, n) => {
		const ws = row.workstream.trim();
		const head = ws && ws !== last ? [{
			kind: "group",
			title: ws
		}] : [];
		if (ws) last = ws;
		return [...head, {
			kind: "item",
			row,
			n
		}];
	});
}
var itemsOf = (r) => [r, ...r.items ?? []];
/** An item's first day and the day after its last; a milestone is a point. */
function daysOf(it, lo) {
	const s0 = parseDay(it.start);
	const s = Number.isFinite(s0) ? s0 : lo;
	const e = parseDay(it.end ?? it.start);
	return it.kind === "milestone" ? [s, s] : [s, (Number.isFinite(e) ? Math.max(e, s) : s) + DAY_MS];
}
/** The timeline: an explicit range from its first day through its last, else whole months around the items. */
function spanOf(state) {
	const days = state.rows.flatMap(itemsOf).filter((it) => it.kind !== "none").map((it) => daysOf(it, NaN));
	const firsts = days.map((d) => d[0]).filter(Number.isFinite);
	const lasts = days.map((d) => Math.max(d[0], d[1] - DAY_MS)).filter(Number.isFinite);
	const month = (ms, n) => Date.UTC(new Date(ms).getUTCFullYear(), new Date(ms).getUTCMonth() + n, 1);
	const anchor = parseDay(state.today);
	const fallback = Number.isFinite(anchor) ? anchor : Date.UTC((/* @__PURE__ */ new Date()).getUTCFullYear(), 0, 1);
	const a = parseDay(state.rangeStart);
	const b = parseDay(state.rangeEnd);
	const lo = Number.isFinite(a) ? a : month(firsts.length ? Math.min(...firsts) : fallback, 0);
	const hi = Number.isFinite(b) ? b + DAY_MS : month(lasts.length ? Math.max(...lasts) : lo, 1);
	return [lo, Math.max(hi, lo + DAY_MS)];
}
var showsDates = (it) => it.dates ?? (it.kind === "milestone" || it.kind === "bracket");
var datesText = (it, [s, e], day) => it.kind === "milestone" ? day(s) : `${day(s)} - ${day(e - DAY_MS)}`;
/** An item's height in bars: arrows and run-on bars are two, the rest one. */
var barsOf = (it, runsOn) => it.kind === "none" ? 0 : it.kind === "arrow" || it.kind === "bar" && runsOn ? 2 : 1;
/** The date lines: today first, each with its caption when it has one. */
function dateLines(state) {
	const day = dateCaption(state);
	const today = parseDay(state.today);
	const lines = (state.dateLines ?? []).map((d) => {
		const ms = parseDay(d.date);
		return {
			ms,
			label: d.label === true ? day(ms) : d.label?.trim() || void 0,
			color: d.color ?? COLORS.ink
		};
	});
	if (Number.isFinite(today)) lines.unshift({
		ms: today,
		label: state.todayLabel?.trim() || day(today),
		color: COLORS.ink
	});
	return lines.filter((l) => Number.isFinite(l.ms));
}
/** The layout at font size fs; `fits` says whether every row got the height its contents need. */
function layoutAt$1(state, fs, tight, floor) {
	const { widthPt: W, heightPt: H } = state;
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const lh = lineHeight(fs);
	const bar = em(fs, SPACE.bar);
	const plain = { size: fs };
	const bold = {
		size: fs,
		bold: true
	};
	const lines = linesOf(state.rows);
	const indent = (l) => l.kind === "item" && l.row.workstream.trim() ? gap : 0;
	const lineOf = (task) => lines.findIndex((l) => l.kind === "item" && l.row.task === task);
	const brackets = (state.ownerBrackets ?? []).flatMap((b) => {
		const [i, j] = [lineOf(b.from), lineOf(b.to)];
		return i < 0 || j < 0 ? [] : [{
			label: b.label,
			from: Math.min(i, j),
			to: Math.max(i, j)
		}];
	});
	const covered = (i) => brackets.some((b) => i >= b.from && i <= b.to);
	const showOwner = state.showOwner ?? (brackets.length > 0 || state.rows.some((r) => r.owner?.trim()));
	const showStatus = state.showHarveyBalls ?? state.rows.some((r) => r.progress !== void 0);
	const ball = em(fs, SPACE.swatch);
	const tag = bar + pad;
	const want = {
		label: Math.max(lineWidth("Activity", bold), ...lines.map((l) => l.kind === "group" ? lineWidth(l.title, bold) : indent(l) + lineWidth(l.row.task, plain))),
		owner: showOwner ? Math.max(lineWidth("Responsible", bold), ...state.rows.map((r) => lineWidth(r.owner ?? "", plain)), ...brackets.map((b) => tag + lineWidth(b.label, plain))) : 0,
		status: showStatus ? Math.max(lineWidth("Status", bold), ball) : 0
	};
	const gaps = gap * (1 + Number(showOwner) + Number(showStatus));
	const small = (s) => ({
		...s,
		size: floor
	});
	const word = (texts, s) => Math.max(0, ...texts.flatMap((t) => t.split(/\s+/)).map((w) => lineWidth(w, small(s))));
	const least = {
		label: Math.max(word(["Activity", ...lines.map((l) => l.kind === "group" ? l.title : "")], bold), ...lines.map((l) => l.kind === "item" ? indent(l) + word([l.row.task], plain) : 0)),
		owner: Math.max(word(["Responsible"], bold), word(state.rows.map((r) => r.owner ?? ""), plain)),
		status: want.status
	};
	const [labelW, ownerW, statusW] = tracks([
		"label",
		"owner",
		"status"
	].map((c) => ({
		min: Math.min(least[c], want[c]),
		want: want[c]
	})), Math.max(0, W * (1 - SPACE.plotShare) - gaps));
	const statusX = W - statusW;
	const ownerX = (showStatus ? statusX - gap : W) - ownerW;
	const time = {
		left: labelW + gap,
		right: (showOwner ? ownerX : showStatus ? statusX : W + gap) - gap
	};
	const [lo, hi] = spanOf(state);
	const axis = timeAxis(lo, hi, time.right - time.left, (n) => lineWidth(n, bold), 2 * pad, {
		units: state.scale,
		weekStart: state.weekStart,
		locale: state.locale
	});
	const x = scale(axis.domain, time.left, time.right);
	const tierH = lh + 2 * pad;
	const header = Math.max(1, axis.tiers.length) * tierH;
	const shades = (state.shading ?? []).flatMap((s) => {
		const [a, b] = [parseDay(s.start), parseDay(s.end) + DAY_MS];
		return Number.isFinite(a) && Number.isFinite(b) && b > lo && a < hi ? [{
			...s,
			a: Math.max(a, lo),
			b: Math.min(b, hi)
		}] : [];
	});
	const marked = dateLines(state).filter((d) => d.ms >= lo && d.ms <= hi);
	const band = 2 * pad + bar + lh;
	const topH = shades.some((s) => s.bracket === "top") ? band : 0;
	const footH = marked.some((d) => d.label) || shades.some((s) => s.bracket === true) ? band : 0;
	const body = rectAt(0, header + topH, W, Math.max(0, H - header - topH - footH));
	const placed = lines.map((l) => l.kind === "group" ? [] : itemsOf(l.row).flatMap((it, k, all) => {
		if (it.kind === "none") return [];
		const days = daysOf(it, lo);
		const [s, e] = days;
		if (e < lo || s > hi || it.kind !== "milestone" && (e === lo || s === hi)) return [];
		const [x0, x1] = [x.map(Math.max(s, lo)), x.map(Math.min(e, hi))];
		const drop = all.slice(0, k).some((o) => {
			const [os, oe] = daysOf(o, lo);
			return o.kind !== "none" && os < e && s < oe;
		});
		return [{
			it,
			k,
			x0,
			x1,
			days,
			runsOn: e > hi,
			drop
		}];
	}));
	const markH = (p) => barsOf(p.it, p.runsOn) * bar + (p.drop ? bar / 2 : 0);
	const blockOf = (ps) => {
		const marks = Math.max(0, ...ps.map(markH));
		return {
			marks,
			block: marks + (ps.some((p) => showsDates(p.it)) ? pad + lh : 0)
		};
	};
	const textH = (l, i) => l.kind === "group" ? cellText$1(l.title, bold, labelW, floor).height : Math.max(cellText$1(l.row.task, plain, labelW - indent(l), floor).height, showOwner && !covered(i) && l.row.owner ? cellText$1(l.row.owner, plain, ownerW, floor).height : 0);
	const need = lines.map((l, i) => {
		const { marks, block } = blockOf(placed[i]);
		return Math.max(lh, textH(l, i), tight ? marks : block, showStatus ? ball : 0) + 2 * pad;
	});
	const total = need.reduce((a, b) => a + b, 0);
	const heights = Math.max(0, ...need) * lines.length <= body.height ? lines.map(() => body.height / lines.length) : total <= body.height ? need.map((h) => h + (body.height - total) / lines.length) : tracks(need.map((want) => ({
		min: 0,
		want
	})), body.height);
	const tops = heights.map((_h, i) => body.top + heights.slice(0, i).reduce((a, b) => a + b, 0));
	return {
		fs,
		pad,
		gap,
		lh,
		bar,
		plain,
		bold,
		W,
		H,
		lo,
		hi,
		axis,
		x,
		time,
		tierH,
		header,
		topH,
		footH,
		body,
		rows: lines.map((l, i) => {
			const r = rectAt(0, tops[i], W, heights[i]);
			const { marks, block } = blockOf(placed[i]);
			return {
				line: l,
				rect: r,
				cy: r.top + (r.height >= block ? (r.height - block) / 2 + marks / 2 : r.height / 2),
				items: placed[i]
			};
		}),
		floor,
		labelW,
		ownerX,
		ownerW,
		statusX,
		showOwner,
		showStatus,
		ball,
		brackets,
		covered,
		indent,
		shades,
		marked,
		tag,
		fits: total <= body.height * (1 + EPS)
	};
}
/**
* The largest step of the font's shrink ladder at which every row fits with room for its captions, else without
* (captions then go beside their items); at the smallest step rows share what there is.
*/
function ganttLayout(given) {
	const state = {
		...given,
		rows: resolveAnchors(given.rows)
	};
	const sizes = sizesFor(fontSizeOf(state));
	const floor = sizes.at(-1);
	for (const tight of [false, true]) for (const fs of sizes) {
		const l = layoutAt$1(state, fs, tight, floor);
		if (l.fits) return l;
	}
	return layoutAt$1(state, floor, true, floor);
}
/** An item's ends where connectors attach, at its row's bar line. */
function endsOf(p, l) {
	return p.it.kind === "milestone" ? [p.x0 - l.bar / 2, p.x0 + l.bar / 2] : [p.x0, p.x1];
}
/** Where a universal connector can attach: the start and end of every item on every row. */
function ganttPoints(state) {
	const l = ganttLayout(state);
	const named = /* @__PURE__ */ new Map();
	for (const r of state.rows) named.set(r.task, (named.get(r.task) ?? 0) + 1);
	return l.rows.flatMap(({ line, cy, items }) => {
		if (line.kind === "group") return [];
		const { task } = line.row;
		return items.flatMap((p) => {
			const [a, b] = endsOf(p, l);
			const y = cy + (p.drop ? l.bar / 2 : 0);
			const ids = [ITEM_KEY(line.n, p.k), ...p.k === 0 && named.get(task) === 1 ? [task] : []];
			const label = `${task || `Row ${line.n + 1}`}${p.k ? ` #${p.k + 1}` : ""}`;
			return ids.flatMap((id) => [{
				id: `${id}|start`,
				label: `${label} · start`,
				x: a,
				y
			}, {
				id: `${id}|end`,
				label: `${label} · end`,
				x: b,
				y
			}]);
		});
	});
}
var rule$1 = (x0, y0, x1, y1, role, stroke, obstacle = "none") => ({
	kind: "line",
	role,
	seg: [{
		x: x0,
		y: y0
	}, {
		x: x1,
		y: y1
	}],
	stroke,
	obstacle
});
var shape = (role, rect, fill, key, extra = {}) => ({
	kind: "rect",
	role,
	key,
	rect,
	fill,
	...extra
});
/** A bracket under a span (or over it, when `up`), with a pointer out of its middle; `y` is its open edge. */
function bracketMarks(x0, x1, y, th, key, color, up = false, curly = false) {
	const w = x1 - x0;
	const cx = (x0 + x1) / 2;
	const dir = up ? -1 : 1;
	const t = curly ? 2 * th : th;
	const body = shape("bracket", rectAt(cx - t / 2, y + dir * t / 2 - w / 2, t, w), void 0, key, {
		preset: curly ? "RightBrace" : "RightBracket",
		rotation: up ? -90 : 90,
		adjustments: curly ? void 0 : [0],
		stroke: {
			color,
			weight: STROKE.axis
		}
	});
	if (curly) return [body];
	return [body, shape("pointer", rectAt(cx - th, up ? y - 2 * th : y + th, 2 * th, th), color, key, {
		preset: "Triangle",
		rotation: up ? 0 : 180
	})];
}
/** A label's candidates beside a mark, in the order of `sides`, each shape tried; above and below also slide sideways. */
function besideSpec(id, text, key, mark, room, fs, floor, sides) {
	const step = em(fs, SPACE.pad);
	const candidates = labelShapes(text, { size: fs }).filter((s) => s.size >= floor * (1 - EPS)).flatMap((s) => sides.flatMap((side, rank) => {
		const c = beside(mark, s, side, fs, em(fs, LABEL_COST.rank * rank + LABEL_COST.shape * s.rank));
		return side === "below" || side === "above" ? [...sliding(c, -s.width / 2, 0, step), ...sliding(c, s.width / 2, 0, step)] : [c];
	}));
	const home = candidates[0]?.box;
	return {
		id,
		text,
		key,
		role: "caption",
		color: COLORS.ink,
		candidates: candidates.filter((c) => contains(room, c.box)),
		home
	};
}
/** Text wrapped into a column: the largest shrink step, not under `floor`, at which it fits; else at the floor. */
function cellText$1(text, style, width, floor, height = 1e400) {
	const m = fit$1(text, style, width * (1 + EPS), 1e400, height * (1 + EPS));
	return m && m.size >= floor * (1 - 1e-9) ? m : measure(text, {
		...style,
		size: floor
	}, width);
}
/** A label in a table cell: the largest shrink step at which it wraps inside, centred vertically. */
function cellSpec(id, text, style, cell, align, role, floor, key) {
	const f = cellText$1(text, style, cell.width, floor, cell.height);
	const m = f.width <= cell.width * (1 + 1e-9) && f.height <= cell.height * (1 + 1e-9) ? f : null;
	const left = (w) => align === "left" ? cell.left : cell.left + (cell.width - w) / 2;
	const candidates = m ? [{
		box: rectAt(left(m.width), cell.top + (cell.height - m.height) / 2, m.width, m.height),
		text: m,
		align,
		cost: 0
	}] : [];
	return {
		id,
		text,
		key,
		role,
		color: COLORS.ink,
		bold: style.bold,
		candidates,
		home: cell
	};
}
/** The Gantt chart as a scene. */
function ganttScene(state) {
	const l = ganttLayout(state);
	const day = dateCaption(state);
	const { fs, pad, bar, W, H, body, time, x } = l;
	const marks = [];
	const specs = [];
	const thin = {
		color: COLORS.ink,
		weight: STROKE.grid
	};
	const axisStroke = {
		color: COLORS.ink,
		weight: STROKE.axis
	};
	for (const s of l.shades) marks.push(shape("shade", rectAt(x.map(s.a), body.top, x.map(s.b) - x.map(s.a), body.height), s.color ?? COLORS.shade, void 0, { obstacle: "none" }));
	for (const t of x.ticks) if (t > l.lo) marks.push(rule$1(x.map(t), body.top, x.map(t), bottom(body), "grid", {
		color: COLORS.grid,
		weight: STROKE.grid
	}));
	l.axis.tiers.forEach((tier, i) => {
		const top = i * l.tierH;
		for (const c of tier.cells) {
			const [x0, x1] = [x.map(c.start), x.map(c.end)];
			if (c.start > l.lo) marks.push(rule$1(x0, top, x0, top + l.tierH, "calendar-rule", thin));
			const name = c.names.find((n) => lineWidth(n, l.bold) + 2 * pad <= x1 - x0);
			if (name) marks.push({
				kind: "text",
				role: "calendar",
				box: rectAt(x0 + pad, top + pad, lineWidth(name, l.bold), l.lh),
				lines: [name],
				style: {
					size: fs,
					bold: true,
					color: COLORS.ink,
					align: "left"
				}
			});
		}
		if (i) marks.push(rule$1(time.left, top, time.right, top, "calendar-rule", thin));
	});
	const titleRow = rectAt(0, l.header - l.tierH, W, l.tierH);
	const titles = [[
		"Activity",
		0,
		l.labelW,
		"left"
	]];
	if (l.showOwner) titles.push([
		"Responsible",
		l.ownerX,
		l.ownerW,
		"left"
	]);
	if (l.showStatus) titles.push([
		"Status",
		l.statusX,
		W - l.statusX,
		"center"
	]);
	for (const [t, left, w, align] of titles) specs.push(cellSpec("title:" + t, t, l.bold, {
		...titleRow,
		left,
		width: w
	}, align, "column-title", l.floor));
	marks.push(rule$1(0, l.header, W, l.header, "header-rule", axisStroke), rule$1(0, bottom(body), W, bottom(body), "header-rule", axisStroke));
	l.rows.forEach(({ line, rect, cy, items }, i) => {
		const cell = (left, width) => ({
			...rect,
			left,
			width
		});
		if (line.kind === "group") {
			if (i) marks.push(rule$1(0, rect.top, W, rect.top, "group-rule", thin));
			specs.push(cellSpec("group:" + i, line.title, l.bold, cell(0, l.labelW), "left", "group", l.floor));
			return;
		}
		const { row, n } = line;
		const ind = l.indent(line);
		specs.push(cellSpec("task:" + i, row.task, l.plain, cell(ind, l.labelW - ind), "left", "task", l.floor));
		if (l.showOwner && !l.covered(i) && row.owner) specs.push(cellSpec("owner:" + i, row.owner, l.plain, cell(l.ownerX, l.ownerW), "left", "owner", l.floor));
		if (l.showStatus && row.progress !== void 0) marks.push(...harveyBall({
			x: l.statusX + (W - l.statusX) / 2,
			y: rect.top + rect.height / 2
		}, Math.min(l.ball, rect.height) / 2, row.progress, COLORS.ink));
		if (row.separator) marks.push(rule$1(0, bottom(rect), W, bottom(rect), "separator", thin));
		const room = cell(time.left, time.right - time.left);
		for (const p of [...items.filter((q) => q.drop), ...items.filter((q) => !q.drop)]) {
			const key = ITEM_KEY(n, p.k);
			const [item, box] = itemMarks(p, cy + (p.drop ? bar / 2 : 0), key, state, l);
			marks.push(...item);
			if (showsDates(p.it)) specs.push(besideSpec("dates:" + key, datesText(p.it, p.days, day), key, box, room, fs, l.floor, [
				"below",
				"right",
				"left"
			]));
			const name = p.it.barLabel?.trim();
			if (name) specs.push(besideSpec("name:" + key, name, key, box, room, fs, l.floor, [
				"right",
				"left",
				"below"
			]));
		}
	});
	l.brackets.forEach((b, i) => {
		const [r0, r1] = [l.rows[b.from].rect, l.rows[b.to].rect];
		const [top, end] = [r0.top + pad, bottom(r1) - pad];
		const key = "owner-bracket:" + i;
		const mid = (top + end) / 2;
		marks.push(shape("bracket", rectAt(l.ownerX, top, bar / 2, end - top), void 0, key, {
			preset: "RightBracket",
			adjustments: [0],
			stroke: axisStroke
		}), shape("pointer", rectAt(l.ownerX + bar / 2, mid - bar / 2, bar, bar / 2), COLORS.ink, key, {
			preset: "Triangle",
			rotation: 90
		}));
		specs.push(cellSpec(key, b.label, l.plain, rectAt(l.ownerX + l.tag, top, l.ownerW - l.tag, end - top), "left", "owner", l.floor, key));
	});
	const foot = rectAt(0, bottom(body), W, l.footH);
	const over = rectAt(0, l.header, W, l.topH);
	l.shades.forEach((s, i) => {
		if (!s.bracket) return;
		const up = s.bracket === "top";
		const key = "shade:" + i;
		const [x0, x1] = [x.map(s.a), x.map(s.b)];
		const y = up ? body.top - pad : bottom(body) + pad;
		marks.push(...bracketMarks(x0, x1, y, bar / 2, key, COLORS.ink, up));
		const box = rectAt(x0, up ? y - bar : y, x1 - x0, bar);
		specs.push(besideSpec(key, `${day(s.a)} - ${day(s.b - DAY_MS)}`, key, box, up ? over : foot, fs, l.floor, [up ? "above" : "below"]));
	});
	const datelines = [];
	l.marked.forEach((d, i) => {
		const at = x.map(d.ms);
		const key = "date-line:" + i;
		datelines.push({
			...rule$1(at, body.top, at, bottom(body), "date-line", {
				color: d.color,
				weight: STROKE.heavy,
				dash: "longDash"
			}, "soft"),
			key,
			breaks: true
		});
		if (!d.label) return;
		const tip = rectAt(at - bar / 2, bottom(body) + pad, bar, bar);
		marks.push(shape("pointer", tip, d.color, key, { preset: "Triangle" }));
		specs.push(besideSpec(key, d.label, key, tip, foot, fs, l.floor, ["below"]));
	});
	const placement = place(specs, [...marks, ...datelines], rectAt(0, 0, W, H), fs);
	marks.push(...breakUnder(datelines, placement));
	marks.push(...labelMarks(placement));
	return {
		width: W,
		height: H,
		marks,
		dropped: placement.dropped
	};
}
/** An item's marks at bar line y, and the box its captions sit beside. */
function itemMarks(p, y, key, state, l) {
	const { bar } = l;
	const { it, x0, x1 } = p;
	const color = it.color ?? (it.kind === "milestone" ? state.milestoneColor : it.kind === "summary" ? state.summaryColor : state.accentColor) ?? COLORS.ink;
	const w = Math.max(x1 - x0, bar / 2);
	const span = (h) => rectAt(x0, y - h / 2, w, h);
	switch (it.kind) {
		case "milestone": {
			const r = rectAt(x0 - bar / 2, y - bar / 2, bar, bar);
			return [[shape("milestone", r, color, key, { preset: "Triangle" })], r];
		}
		case "summary": {
			const r = span(bar);
			const tri = (cx) => shape("summary", rectAt(cx - bar / 2, r.top, bar, bar), color, key, {
				preset: "Triangle",
				rotation: 180
			});
			return [[
				shape("summary", span(bar / 2), color, key),
				tri(x0),
				tri(x0 + w)
			], rectAt(x0 - bar / 2, r.top, w + bar, bar)];
		}
		case "arrow": {
			const r = span(2 * bar);
			return [[shape("arrow", r, PROCESS, key, {
				preset: "HomePlate",
				stroke: {
					color: COLORS.ink,
					weight: STROKE.axis
				}
			})], r];
		}
		case "bracket": {
			const r = span(bar);
			return [bracketMarks(x0, x0 + w, r.top, bar / 2, key, color, false, it.bracketStyle === "curly"), r];
		}
		default: {
			if (p.runsOn) {
				const r = span(2 * bar);
				return [[shape("bar", r, color, key, { preset: "RightArrow" })], r];
			}
			const r = span(bar);
			if (it.style !== "dashed") return [[shape("bar", r, color, key)], r];
			const h = STROKE.heavy / 2;
			return [[shape("bar", rectAt(r.left + h, r.top + h, r.width - 2 * h, r.height - 2 * h), COLORS.paper, key, { stroke: {
				color,
				weight: STROKE.heavy,
				dash: "dash"
			} })], r];
		}
	}
}
function insertGanttRow(state, index, row) {
	const rows = [...state.rows];
	rows.splice(Math.max(0, Math.min(rows.length, index)), 0, row);
	return {
		...state,
		rows
	};
}
/** Deletes the row at `index`. */
function deleteGanttRow(state, index) {
	return {
		...state,
		rows: state.rows.filter((_, i) => i !== index)
	};
}
/** Moves a row to a new position, as dragging a row's handle does. */
function moveGanttRow(state, from, to) {
	const rows = [...state.rows];
	const [row] = rows.splice(from, 1);
	if (row) rows.splice(Math.max(0, Math.min(rows.length, to)), 0, row);
	return {
		...state,
		rows
	};
}
function renderGantt(slide, state) {
	emit(ganttScene(state), slide);
}
var ganttComponent = {
	type: "reducto.gantt",
	fallback: (state) => chartFallback(state, (slide) => {
		const frame = slide.shapes.addGeometricShape("Rectangle", {
			left: 0,
			top: 0,
			width: state.widthPt,
			height: state.heightPt
		});
		frame.fill.clear();
		frame.lineFormat.visible = false;
		renderGantt(slide, state);
	})
};
// src/core/components/mekko.ts
var MekkoColumn = strictObject({
	label: string().regex(/\S/),
	/** One value per series, in the data's own units: on the percent axis a column is as wide as their total. */
	values: array(number().nonnegative()),
	/** Column width on a unit axis (`axis: "unit"`), the column total when unset. The percent axis ignores it. */
	width: number().optional(),
	/** The category's 100%= value: % cells stand for that share of it. */
	hundred: number().optional()
});
var MekkoOther = strictObject({
	/** Series moved into Other (Move to Other Series). */
	series: array(string()).optional(),
	/** Segments under this % of their column join too. */
	cutoff: number().min(0).max(100).optional(),
	/** 0-based columns that have an Other segment; all by default. */
	columns: array(number()).optional(),
	name: string().optional(),
	/** A solid fill instead of the black-on-white hatch. */
	color: string().optional()
});
var MekkoState = strictObject({
	widthPt: number(),
	heightPt: number(),
	/** Label font size in points (14 by default). */
	fontSize: number().optional(),
	unitPrefix: string().optional(),
	unitSuffix: string().optional(),
	/** Label decimals; by default as many as the most precise cell. */
	decimals: number().optional(),
	series: array(NamedSeries),
	columns: array(MekkoColumn),
	bracket: strictObject({
		from: number(),
		to: number(),
		label: string().optional()
	}).nullable().optional(),
	/** Show the value axis and name series right of the last column; by default it is hidden and series are named left of the first. */
	/** Trace the exposed edge of the columns. */
	ridge: boolean().optional(),
	axisMax: number().positive().optional(),
	gridlines: boolean().optional(),
	/** Mean column height on a unit axis, optionally weighted by column width. */
	average: _enum(["mean", "weighted"]).optional(),
	percentAxis: boolean().optional(),
	/** "unit": columns are as tall as their totals on one scale and segments show values (Mekko with unit axis). */
	axis: _enum(["percent", "unit"]).optional(),
	/** Other Series: chosen segments merge into one hatched segment on top of their column. */
	other: MekkoOther.nullable().optional(),
	/** The datasheet has a 100%= row under the categories. */
	baseRow: boolean().optional(),
	/** The datasheet has a Width (X extent) row under the categories. */
	widthRow: boolean().optional(),
	/** The datasheet runs categories down column A (Transpose Rows and Columns). */
	transposed: boolean().optional(),
	datasheet: Datasheet.optional()
});
/** The Other segment's colour where a hatch cannot be drawn. */
var OTHER_GREY = "#D9D9D9";
/** The sheet's first series stacks on top, so the bottom segment is the last series. */
var stackOrder = (state) => state.series.map((ser, si) => [ser, si]).reverse();
/** Whether a series' segment in a column goes into Other. */
function inOther(other, ci, name, share) {
	if (!other || other.columns && !other.columns.includes(ci)) return false;
	return Boolean(other.series?.includes(name)) || share < Math.max(0, other.cutoff ?? 0) / 100;
}
/** A column's segments bottom-up, small ones folded into the Other segment on top. */
function columnSegments(state, ci) {
	const col = state.columns[ci];
	if (!col) return [];
	const total = col.values.reduce((a, b) => a + Math.max(0, b), 0) || 1;
	let rest = 0;
	const segs = [];
	for (const [ser, si] of stackOrder(state)) {
		const val = Math.max(0, col.values[si] ?? 0);
		if (val <= 0) continue;
		if (inOther(state.other, ci, ser.name, val / total)) rest += val;
		else segs.push({
			name: ser.name,
			color: ser.color,
			val
		});
	}
	if (rest > 0) segs.push({
		name: state.other?.name ?? "Other",
		color: state.other?.color ?? OTHER_GREY,
		val: rest,
		other: true
	});
	return segs;
}
var DEFAULT_MEKKO = {
	widthPt: 864,
	heightPt: 392,
	unitPrefix: "$",
	unitSuffix: "B",
	series: [
		{
			name: "Enterprise",
			color: "#1E3A5F"
		},
		{
			name: "Mid-Market",
			color: "#2E6F9E"
		},
		{
			name: "SMB",
			color: "#7CB4D8"
		},
		{
			name: "Self-Serve",
			color: "#CBD5E1"
		}
	],
	columns: [
		{
			label: "North America",
			values: [
				26,
				14,
				8,
				4
			]
		},
		{
			label: "EMEA",
			values: [
				13,
				10,
				6,
				3
			]
		},
		{
			label: "APAC",
			values: [
				6,
				7,
				6,
				5
			]
		},
		{
			label: "LATAM",
			values: [
				2,
				3,
				4,
				3
			]
		}
	],
	bracket: {
		from: 0,
		to: 1
	}
};
var sum$3 = (xs) => xs.reduce((a, b) => a + b, 0);
/** Geometry shared by the scene and the connector points: the plot, each column's band and segment rects. */
function layout$2(state) {
	const W = state.widthPt;
	const H = state.heightPt;
	const fs = fontSizeOf(state);
	const frame = rectAt(0, 0, W, H);
	const pad = em(fs, SPACE.pad);
	const unit = state.axis === "unit";
	const decimals = state.decimals ?? dataDecimals(state.columns.flatMap((c) => c.values));
	const fmt = (v) => fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", decimals);
	const cols = state.columns.map((c, ci) => {
		const segs = columnSegments(state, ci);
		return {
			label: c.label,
			segs,
			total: sum$3(segs.map((s) => s.val))
		};
	});
	const basis = cols.map((c, ci) => unit ? Math.max(0, state.columns[ci].width ?? c.total) : c.total);
	const basisSum = sum$3(basis) || 1;
	const top = unit ? Math.max(EPS, state.axisMax ?? 0, ...cols.map((c) => c.total)) : 100;
	const valueScale = (plot) => {
		return scale(fitTicks((k) => linear(0, top, k, {
			min: 0,
			max: top
		}), plot.height, () => lineHeight(fs), em(fs, SPACE.tickSpace)), bottom(plot), plot.top);
	};
	const bands = (plot) => {
		let at = 0;
		return basis.map((b) => {
			const a = at;
			at += b;
			return [plot.left + plot.width * a / basisSum, plot.left + plot.width * at / basisSum];
		});
	};
	const names = state.percentAxis ? "right" : "left";
	const nameList = [...state.series.map((s) => s.name), ...cols.some((c) => c.segs.some((s) => s.other)) ? [state.other?.name ?? "Other"] : []];
	const gutter = Math.min(W * (1 - SPACE.plotShare) / 2, Math.max(0, ...nameList.map((n) => labelShapes(n, { size: fs })[0]?.width ?? 0)));
	const guides = [{
		side: names,
		size: () => gutter + pad
	}];
	const valueAxis = state.percentAxis ? axis({
		side: "left",
		scaleFor: valueScale,
		format: (v) => unit ? fmt(v) : `${v}%`,
		fontSize: fs
	}) : null;
	if (valueAxis) guides.push(valueAxis.guide);
	const categories = categoryAxis({
		side: "bottom",
		texts: cols.map((c) => c.label),
		slots: bands,
		fontSize: fs,
		role: "category"
	});
	const ends = (plot) => cols.map((c) => unit ? valueScale(plot).map(c.total) : plot.top);
	const totals = categoryAxis({
		side: "top",
		texts: cols.map((c) => fmt(c.total)),
		slots: bands,
		ends,
		fontSize: fs,
		role: "total"
	});
	guides.push(categories.guide, totals.guide);
	const br = state.bracket;
	const span = br && cols[Math.min(br.from, br.to)] && cols[Math.max(br.from, br.to)] ? [Math.min(br.from, br.to), Math.max(br.from, br.to)] : null;
	if (span) guides.push({
		side: "top",
		layer: 1,
		size: () => lineHeight(fs) + pad + SPACE.tick
	});
	const { plot, slots } = dock(frame, guides, pad);
	const y = valueScale(plot);
	const xs = bands(plot);
	return {
		y,
		basis,
		W,
		H,
		fs,
		frame,
		pad,
		unit,
		fmt,
		plot,
		columns: cols.map((c, ci) => {
			const [x0, x1] = xs[ci];
			const h = (v) => unit ? bottom(plot) - y.map(v) : plot.height * v / (c.total || 1);
			let at = bottom(plot);
			const rects = c.segs.map((s) => {
				const r = rectAt(x0, at - h(s.val), x1 - x0, h(s.val));
				at = r.top;
				return r;
			});
			return {
				...c,
				x0,
				x1,
				rects
			};
		}),
		names,
		gutter,
		valueAxis,
		categories,
		totals,
		span,
		bracketSlot: slots.at(-1)
	};
}
/** The Mekko as marks: segments, the value axis, the bracket and every label placed in one call. */
function mekkoScene(state) {
	const L = layout$2(state);
	const { fs, frame, pad, plot, columns } = L;
	const marks = [];
	const specs = [];
	const style = { size: fs };
	const separator = {
		color: COLORS.onDark,
		weight: STROKE.axis
	};
	columns.forEach((c, ci) => c.segs.forEach((s, k) => {
		const rect = c.rects[k];
		const key = `seg:${ci}:${k}`;
		const hatch = s.other && !state.other?.color;
		marks.push({
			kind: "rect",
			role: "segment",
			key,
			rect,
			fill: s.color,
			stroke: separator,
			hatch: hatch ? COLORS.ink : void 0
		});
		const text = L.unit ? L.fmt(s.val) : `${Math.round(s.val / (c.total || 1) * 100)}%`;
		const shapes = labelShapes(text, style);
		specs.push({
			id: `value:${key}`,
			text,
			key,
			role: "value",
			color: COLORS.ink,
			candidates: inOrBeside(rect, shapes, fs, [], !hatch && isDark(s.color) ? COLORS.onDark : COLORS.ink),
			home: centred(centre(rect), shapes[0]).box
		});
	}));
	if (state.ridge) {
		const ridge = columns.flatMap((c) => {
			const y = c.rects.at(-1)?.top ?? bottom(plot);
			return [{
				x: c.x0,
				y
			}, {
				x: c.x1,
				y
			}];
		});
		marks.push({
			kind: "path",
			role: "ridge",
			points: ridge,
			stroke: {
				color: COLORS.ink,
				weight: STROKE.axis * 2
			}
		});
	}
	if (state.gridlines) for (const v of L.y.ticks) {
		const y = L.y.map(v);
		marks.push({
			...line$1({
				x: plot.left,
				y
			}, {
				x: right(plot),
				y
			}, "grid", {
				color: COLORS.hairline,
				weight: STROKE.grid
			}),
			obstacle: "none"
		});
	}
	if (state.average && L.unit) {
		const weights = L.basis.map((w) => state.average === "weighted" ? w : 1);
		if (sum$3(weights) > 0) {
			const y = L.y.map(sum$3(columns.map((c, i) => c.total * weights[i])) / sum$3(weights));
			marks.push({
				...line$1({
					x: plot.left,
					y
				}, {
					x: right(plot),
					y
				}, "average", {
					color: COLORS.ink,
					weight: STROKE.axis,
					dash: "dash"
				}),
				breaks: true
			});
		}
	}
	if (L.valueAxis) marks.push(...L.valueAxis.marks(plot));
	const edge = L.names === "left" ? columns[0] : columns.at(-1);
	if (edge) {
		const anchorOf = (name) => {
			const k = edge.segs.findIndex((s) => s.name === name);
			if (k >= 0) return edge.rects[k];
			const other = edge.segs.findIndex((s) => s.other);
			return state.series.some((s) => s.name === name) && other >= 0 ? edge.rects[other] : void 0;
		};
		const nameList = [...state.series.map((s) => s.name), ...edge.segs.some((s) => s.other) ? [state.other?.name ?? "Other"] : []];
		for (const name of new Set(nameList)) {
			const r = anchorOf(name);
			if (!r) continue;
			const k = edge.rects.indexOf(r);
			const shapes = labelShapes(name, style).filter((m) => m.width <= L.gutter);
			const step = pad;
			const candidates = shapes.flatMap((m) => {
				const home = {
					box: rectAt(L.names === "left" ? plot.left - pad - m.width : right(plot) + pad, centre(r).y - m.height / 2, m.width, m.height),
					text: m,
					align: L.names === "left" ? "right" : "left",
					cost: em(fs, m.rank)
				};
				return [...sliding(home, 0, frame.top - home.box.top, step), ...sliding(home, 0, bottom(frame) - bottom(home.box), step)].map((c) => {
					const cy = centre(c.box).y;
					if (cy >= r.top && cy <= bottom(r)) return c;
					const bx = L.names === "left" ? right(c.box) : c.box.left;
					const ex = L.names === "left" ? plot.left : right(plot);
					return {
						...c,
						leader: [{
							x: bx,
							y: cy
						}, {
							x: ex,
							y: Math.min(bottom(r), Math.max(r.top, cy))
						}]
					};
				});
			});
			const m = labelShapes(name, style)[0];
			const home = rectAt(L.names === "left" ? plot.left - pad - m.width : right(plot) + pad, centre(r).y - m.height / 2, m.width, m.height);
			specs.push({
				id: `name:${name}`,
				text: name,
				key: `seg:${columns.indexOf(edge)}:${k}`,
				role: "series",
				color: COLORS.ink,
				priority: 1,
				candidates,
				home
			});
		}
	}
	specs.push(...L.categories.specs(plot), ...L.totals.specs(plot));
	if (L.span) {
		const [a, b] = L.span;
		const x0 = columns[a].x0;
		const x1 = columns[b].x1;
		const yb = bottom(L.bracketSlot) - SPACE.tick;
		const ink = (a, b, c, d) => ({
			...line$1({
				x: a,
				y: b
			}, {
				x: c,
				y: d
			}, "bracket"),
			obstacle: "hard"
		});
		marks.push(ink(x0, yb, x1, yb), ink(x0, yb, x0, yb + SPACE.tick), ink(x1, yb, x1, yb + SPACE.tick));
		const spanSum = sum$3(columns.slice(a, b + 1).map((c) => c.total));
		const grand = sum$3(columns.map((c) => c.total)) || 1;
		const text = state.bracket?.label?.trim() || `${L.fmt(spanSum)} (${Math.round(spanSum / grand * 100)}% of total)`;
		const candidates = labelShapes(text, style).map((m) => {
			return {
				box: rectAt(Math.max(frame.left, Math.min(right(frame) - m.width, (x0 + x1) / 2 - m.width / 2)), yb - pad - m.height, m.width, m.height),
				text: m,
				align: "center",
				cost: em(fs, m.rank)
			};
		});
		specs.push({
			id: "bracket",
			text,
			role: "bracket",
			color: COLORS.ink,
			priority: 1,
			candidates
		});
	}
	const placement = place(specs, marks, inset(frame, 0), fs);
	marks.push(...labelMarks(placement));
	return {
		width: L.W,
		height: L.H,
		marks: state.average ? breakUnder(marks, placement) : marks,
		dropped: placement.dropped
	};
}
/** Where a universal connector can attach: each segment's top corners and each column's base corners. */
function mekkoPoints(state) {
	const { plot, columns } = layout$2(state);
	return columns.flatMap((c) => {
		const pair = (id, label, y) => [{
			id: `${c.label}|${id}|a`,
			label: `${c.label} · ${label} left`,
			x: c.x0,
			y
		}, {
			id: `${c.label}|${id}|b`,
			label: `${c.label} · ${label} right`,
			x: c.x1,
			y
		}];
		return [...pair("", "base", bottom(plot)), ...c.segs.flatMap((s, k) => pair(s.name, s.name, c.rects[k].top))];
	});
}
function renderMekko(slide, state) {
	emit(mekkoScene(state), slide);
}
var mekkoComponent = {
	type: "reducto.mekko",
	fallback: (state) => chartFallback(state, (slide) => renderMekko(slide, state))
};
// src/core/chart/sectors.ts
/** Shared by placement and SVG. The caller has already chosen the drawing order. */
function sectors(slices, rotation) {
	const total = slices.reduce((sum, s) => sum + s.value, 0) || 1;
	let angle = radians(rotation);
	return slices.map((data) => {
		const startAngle = angle;
		const share = data.value / total;
		angle += share * 2 * Math.PI;
		return {
			data,
			startAngle,
			endAngle: angle,
			share
		};
	});
}
// src/core/components/pie.ts
var PieSlice = strictObject({
	label: string(),
	value: number().nonnegative(),
	color: string().optional()
});
/** Slice order: sheet order either way round, or sorted clockwise. */
var PieOrder = _enum([
	"sheet-cw",
	"sheet-ccw",
	"asc-cw",
	"desc-cw"
]);
var PieState = strictObject({
	/** Label font size in points (14 by default). */
	fontSize: number().optional(),
	widthPt: number(),
	heightPt: number(),
	slices: array(PieSlice),
	/** Hole diameter as a percent of the pie; 0 draws a pie, 10–90 a doughnut. */
	holePct: number(),
	order: PieOrder,
	/** Where the first slice starts, in degrees clockwise from 12 o'clock. */
	rotation: number(),
	labelContent: _enum([
		"percent",
		"value",
		"both"
	]),
	/** Category names beside their slices, in a legend, or hidden. */
	categories: _enum([
		"outside",
		"legend",
		"none"
	]),
	/** Text in the doughnut hole. */
	title: string().optional(),
	/** The label of the slice pulled out of the pie. */
	pulled: string().optional(),
	/** Slice colours in order, reused when there are more slices. */
	colors: array(string()),
	unitPrefix: string().optional(),
	unitSuffix: string().optional(),
	decimals: number().optional(),
	/** The datasheet runs categories down column A (Transpose Rows and Columns). */
	transposed: boolean().optional(),
	datasheet: Datasheet.optional()
});
var DEFAULT_PIE = {
	widthPt: 416,
	heightPt: 300,
	slices: [
		{
			label: "Private insurance",
			value: 62
		},
		{
			label: "Medicare",
			value: 14
		},
		{
			label: "Medicaid",
			value: 12
		},
		{
			label: "Medicare Advantage",
			value: 8
		},
		{
			label: "Uninsured",
			value: 4
		}
	],
	holePct: 50,
	order: "sheet-cw",
	rotation: 0,
	labelContent: "percent",
	categories: "outside",
	title: "N = 52",
	colors: [
		"#1E3A5F",
		"#2E6F9E",
		"#7CB4D8",
		"#CBD5E1",
		"#64748B",
		"#94A3B8"
	]
};
/** Slices in drawing order with their colours and angles; zero slices take no room. */
function placeSlices(state) {
	const coloured = state.slices.map((s, i) => ({
		...s,
		value: Math.max(0, s.value),
		color: s.color || state.colors[i % Math.max(1, state.colors.length)] || COLORS.fallback
	}));
	return sectors(state.order === "asc-cw" ? [...coloured].sort((a, b) => a.value - b.value) : state.order === "desc-cw" ? [...coloured].sort((a, b) => b.value - a.value) : state.order === "sheet-ccw" ? [...coloured].reverse() : coloured, state.rotation).map(({ data, startAngle, endAngle, share }) => ({
		...data,
		from: startAngle,
		to: endAngle,
		share
	}));
}
function valueText(state, s) {
	const pct = `${Math.round(s.share * 100)}%`;
	const val = fmtVal(s.value, state.unitPrefix ?? "", state.unitSuffix ?? "", state.decimals);
	if (state.labelContent === "value") return val;
	if (state.labelContent === "both") return `${val} (${pct})`;
	return pct;
}
/** The text beside a slice: its category, with the value when the value does not fit inside. */
function besideText(state, s, inside) {
	const cat = state.categories === "outside" ? s.label : "";
	if (inside) return cat;
	return cat ? `${cat} ${valueText(state, s)}` : valueText(state, s);
}
var mid = (s) => (s.from + s.to) / 2;
/** The unit vector at an angle clockwise from 12 o'clock (y down). */
var dirOf = (a) => ({
	x: Math.sin(a),
	y: -Math.cos(a)
});
var along = (c, d, r) => ({
	x: c.x + d.x * r,
	y: c.y + d.y * r
});
var dist = (a, b) => Math.hypot(a.x - b.x, a.y - b.y);
/** Whether a box lies on a slice's fill, a pad clear of its rim, its hole and its edges. */
function onSlice(box, c, inner, r, s, pad) {
	if ([box.left, right(box)].flatMap((x) => [box.top, bottom(box)].map((y) => ({
		x,
		y
	}))).some((p) => dist(p, c) > r - pad) || dist(nearestIn(box, c), c) < inner + pad) return false;
	const span = s.to - s.from;
	if (span >= 2 * Math.PI - 1e-9) return true;
	const grown = inset(box, -pad);
	if ([s.from, s.to].some((a) => segmentMeetsRect([c, along(c, dirOf(a), r)], grown))) return false;
	const m = centre(box);
	return ((Math.atan2(m.x - c.x, c.y - m.y) - s.from) % (2 * Math.PI) + 2 * Math.PI) % (2 * Math.PI) <= span;
}
/** Spots for a value on its slice: along the bisector from the rim inward, the rim first. */
function insideCandidates(text, s, c, inner, r, fs) {
	const d = dirOf(mid(s));
	const pad = em(fs, SPACE.pad);
	const step = em(fs, SPACE.gap);
	const color = isDark(s.color) ? COLORS.onDark : COLORS.ink;
	return labelShapes(text, { size: fs }).flatMap((m) => {
		const out = [];
		const rim = r - pad - m.width / 2 * Math.abs(d.x) - m.height / 2 * Math.abs(d.y);
		for (let rho = rim; rho >= inner; rho -= step) {
			const cand = centred(along(c, d, rho), m, rim - rho + em(fs, LABEL_COST.shape * m.rank));
			if (onSlice(cand.box, c, inner, r, s, pad)) out.push({
				...cand,
				color
			});
		}
		return out;
	});
}
var legendItems$1 = (state, slices) => state.categories === "legend" ? slices.map((s) => ({
	text: s.label,
	color: s.color,
	swatch: "square"
})) : [];
var legendOf$1 = (state, slices) => legend(legendItems$1(state, slices), fontSizeOf(state), state.widthPt * (1 - SPACE.plotShare) / 2);
/**
* The largest pie whose disc, pulled slice and labels off the rim fit beside the legend. A value that does not fit
* on its slice joins the label outside, which shrinks the pie, so values only ever move out and the solve ends.
*/
function pieFrame(state, cap = 1e400) {
	const slices = placeSlices(state).filter((s) => s.value > 0);
	const fs = fontSizeOf(state);
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const leg = legendOf$1(state, slices);
	const docked = dock(rectAt(0, 0, state.widthPt, state.heightPt), [{
		side: "right",
		size: () => leg.width ? leg.width + gap : 0
	}], gap);
	const plot = docked.plot;
	const pulled = slices.findIndex((s) => s.label === state.pulled);
	const pullOf = (i) => i === pulled ? OFFICE.pieExplosion : 0;
	const floor = SPACE.plotShare * Math.min(plot.width, plot.height) / 2;
	let inside = slices.map(() => true);
	for (;;) {
		const shapes = slices.map((s, i) => {
			const t = besideText(state, s, inside[i]);
			return t ? labelShapes(t, { size: fs }) : [];
		});
		const reachesAt = (step, r) => {
			const sides = {
				left: [],
				right: [],
				top: [],
				bottom: []
			};
			slices.forEach((s, i) => {
				const d = dirOf(mid(s));
				const k = 1 + pullOf(i);
				sides.left.push({
					a: 1 - d.x * pullOf(i),
					b: 0
				});
				sides.right.push({
					a: 1 + d.x * pullOf(i),
					b: 0
				});
				sides.top.push({
					a: 1 - d.y * pullOf(i),
					b: 0
				});
				sides.bottom.push({
					a: 1 + d.y * pullOf(i),
					b: 0
				});
				const m = shapes[i][Math.min(step, shapes[i].length - 1)];
				if (!m) return;
				const o = touching({
					x: d.x * r * pullOf(i),
					y: d.y * r * pullOf(i),
					r
				}, d, m.width, m.height, pad);
				sides.left.push({
					a: -d.x * k,
					b: -o.left + d.x * k * r
				});
				sides.right.push({
					a: d.x * k,
					b: right(o) - d.x * k * r
				});
				sides.top.push({
					a: -d.y * k,
					b: -o.top + d.y * k * r
				});
				sides.bottom.push({
					a: d.y * k,
					b: bottom(o) - d.y * k * r
				});
			});
			return sides;
		};
		const steps = Math.max(1, ...shapes.map((s) => s.length));
		let sides = reachesAt(0, 0);
		let radius = 0;
		for (let step = 0; step < steps && radius < floor; step++) {
			radius = Math.min(Math.min(plot.width, plot.height) / 2, Math.max(cap, floor));
			for (let round = 0; round < 32; round++) {
				sides = reachesAt(step, radius);
				const next = Math.min(fitSpan(sides.left, sides.right, plot.width), fitSpan(sides.top, sides.bottom, plot.height));
				if (next >= radius - 1e-9) break;
				radius = next;
			}
		}
		radius = Math.max(radius, floor);
		const centreOn = (lo, room, back, fwd) => {
			const [b, f] = [reachAt(back, radius), reachAt(fwd, radius)];
			return lo + (b + f <= room ? (room - b - f) / 2 + b : room / 2);
		};
		const center = {
			x: centreOn(plot.left, plot.width, sides.left, sides.right),
			y: centreOn(plot.top, plot.height, sides.top, sides.bottom)
		};
		const inner = radius * state.holePct / 100;
		const next = slices.map((s, i) => inside[i] && insideCandidates(valueText(state, s), s, along(center, dirOf(mid(s)), radius * pullOf(i)), inner, radius, fs).length > 0);
		if (next.every((v, i) => v === inside[i])) return {
			slices,
			center,
			radius,
			inside,
			pulled,
			floor,
			legendSlot: leg.width ? docked.slots[0] : void 0
		};
		inside = next;
	}
}
var PIE = "pie";
/** Directions for a label off a slice: its bisector, then the compass directions within a right angle of it, nearest first. */
function dirsFor(a) {
	const d = dirOf(a);
	const dot = (p) => p.x * d.x + p.y * d.y;
	return [d, ...PREFERRED.filter((p) => dot(p) > EPS).sort((p, q) => dot(q) - dot(p))];
}
/** A pie's frame and scene: the pie gives up radius, down to its floor, before it drops a label. */
function solvePie(state) {
	const step = em(fontSizeOf(state), SPACE.gap);
	let f = pieFrame(state);
	let scene = drawPie(state, f);
	while (scene.dropped.length && f.radius - step >= f.floor) {
		f = pieFrame(state, f.radius - step);
		scene = drawPie(state, f);
	}
	return {
		f,
		scene
	};
}
/** A pie or doughnut as a scene: the native pie, values on their slices, names off the rim, the legend. */
var pieScene = (state) => solvePie(state).scene;
function drawPie(state, f) {
	const W = state.widthPt;
	const H = state.heightPt;
	const scene = {
		width: W,
		height: H,
		marks: [],
		dropped: []
	};
	if (!f.slices.length) return scene;
	const fs = fontSizeOf(state);
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const frame = rectAt(0, 0, W, H);
	const { slices, center, radius, pulled } = f;
	const pull = OFFICE.pieExplosion;
	const centreOf = (i) => along(center, dirOf(mid(slices[i])), i === pulled ? radius * pull : 0);
	const marks = scene.marks;
	marks.push({
		kind: "rect",
		role: "frame",
		rect: frame,
		obstacle: "none"
	});
	const side = 2 * radius * (pulled >= 0 ? 1 + pull : 1);
	const discs = [{
		...center,
		r: radius
	}, ...pulled >= 0 ? [{
		...centreOf(pulled),
		r: radius
	}] : []];
	marks.push({
		kind: "native",
		role: "pie",
		plot: rectAt(center.x - side / 2, center.y - side / 2, side, side),
		chart: {
			type: "pie",
			slices: slices.map(({ label, value, color }) => ({
				label,
				value,
				color
			})),
			hole: state.holePct,
			firstAngle: state.rotation,
			pulled: pulled >= 0 ? {
				index: pulled,
				percent: pull * 100
			} : void 0
		},
		drawn: discs.map((disc) => ({
			kind: "disc",
			role: "pie",
			key: PIE,
			disc,
			fill: slices[0].color
		}))
	});
	if (f.legendSlot) {
		const leg = legendOf$1(state, slices);
		const top = Math.max(0, Math.min(H - leg.height, center.y - leg.height / 2));
		const entries = fitEntries(leg.marks({
			x: f.legendSlot.left + gap,
			y: top
		}), frame, "no room in the legend");
		marks.push(...entries.marks);
		scene.dropped.push(...entries.dropped);
	}
	const inner = radius * state.holePct / 100;
	const specs = slices.flatMap((s, i) => {
		const out = [];
		const c = centreOf(i);
		const value = valueText(state, s);
		if (f.inside[i]) out.push({
			id: `value:${i}`,
			text: value,
			role: "value",
			key: PIE,
			color: COLORS.ink,
			candidates: insideCandidates(value, s, c, inner, radius, fs)
		});
		const text = besideText(state, s, f.inside[i]);
		const rim = along(c, dirOf(mid(s)), radius + STROKE.leader / 2);
		if (text) out.push({
			id: `name:${i}`,
			text,
			role: "name",
			key: `slice:${i}`,
			color: COLORS.ink,
			candidates: around({
				...c,
				r: radius
			}, labelShapes(text, { size: fs }), frame, fs, dirsFor(mid(s)), rim)
		});
		return out;
	});
	if (state.title && inner > 0) {
		const hole = {
			...center,
			r: inner - pad
		};
		specs.push({
			id: "title",
			text: state.title,
			role: "title",
			key: PIE,
			color: COLORS.ink,
			priority: 1,
			candidates: labelShapes(state.title, { size: fs }).filter((m) => m.lines.length === 1).map((m) => centred(center, m, em(fs, LABEL_COST.shape * m.rank))).filter((c) => rectInDisc(c.box, hole)),
			home: rectAt(center.x - inner, center.y - inner, 2 * inner, 2 * inner)
		});
	}
	const placed = place(specs, marks, frame, fs);
	marks.push(...labelMarks(placed));
	scene.dropped.push(...placed.dropped);
	return scene;
}
function renderPie(slide, state) {
	emit(pieScene(state), slide);
}
/** The pie's centre and, per slice, its two edges and the middle of its arc. */
function piePoints(state) {
	const { slices, center, radius, pulled } = solvePie(state).f;
	if (!slices.length) return [];
	const points = [{
		id: "centre",
		label: "Centre",
		...center
	}];
	slices.forEach((s, i) => {
		const c = along(center, dirOf(mid(s)), i === pulled ? radius * OFFICE.pieExplosion : 0);
		const rim = (id, label, a) => ({
			id: `${s.label}|${id}`,
			label: `${s.label} · ${label}`,
			...along(c, dirOf(a), radius)
		});
		points.push(rim("from", "start edge", s.from), rim("mid", "arc middle", mid(s)), rim("to", "end edge", s.to));
	});
	return points;
}
var pieComponent = {
	type: "reducto.pie",
	fallback: (state) => chartFallback(state, (slide) => renderPie(slide, state))
};
// src/core/chart/layers.ts
function layer(definition) {
	return {
		...definition,
		kind: "custom"
	};
}
/** One plan per render. Data, guides, geometry and label candidates share the same category order. */
function planLayers(categories, horizontal, frame, fontSize, layers) {
	const domain = (axis) => {
		const values = layers.flatMap((l) => l.domains?.[axis] ?? []);
		if (values.some((v) => !Number.isFinite(v))) throw new Error(`Invalid ${axis} domain value`);
		return values;
	};
	const primary = domain("primary");
	const secondary = domain("secondary");
	const ordered = [...layers.filter((l) => l.phase !== "annotation"), ...layers.filter((l) => l.phase === "annotation")];
	const guides = ordered.flatMap((l) => l.guides ?? []);
	const indexes = /* @__PURE__ */ new Map();
	categories.forEach((c, i) => {
		if (!indexes.has(c)) indexes.set(c, i);
	});
	function layout(coords, slots) {
		const anchors = /* @__PURE__ */ new Map();
		const anchor = (category, series) => series && anchors.get(series)?.get(category) || coords.anchor(category, series);
		const scale = (axis = "primary") => {
			const s = coords[axis];
			if (!s) throw new Error(`No ${axis} scale. Contribute values to domains.${axis} first.`);
			return s;
		};
		const point = (category, value, axis) => {
			const i = indexes.get(category);
			if (i === void 0) throw new Error(`Unknown category "${category}"`);
			if (!Number.isFinite(value)) throw new Error("Layer values must be finite");
			const u = coords.centre(i), v = scale(axis).map(value);
			return horizontal ? {
				x: v,
				y: u
			} : {
				x: u,
				y: v
			};
		};
		const marks = [], labels = [], dropped = [];
		let offset = 0;
		for (const l of ordered) {
			const end = offset + (l.guides?.length ?? 0);
			const out = l.layout({
				plot: coords.plot,
				frame,
				fontSize,
				categories,
				horizontal,
				scale,
				point,
				anchor,
				slots: slots.slice(offset, end)
			});
			offset = end;
			marks.push(...out.marks ?? []);
			labels.push(...out.labels ?? []);
			dropped.push(...out.dropped ?? []);
			for (const a of out.anchors ?? []) {
				if (!indexes.has(a.category)) throw new Error(`Unknown category "${a.category}"`);
				if (anchor(a.category, a.series)) throw new Error(`Duplicate anchor for ${a.series} at ${a.category}`);
				if (!anchors.has(a.series)) anchors.set(a.series, /* @__PURE__ */ new Map());
				anchors.get(a.series).set(a.category, a.at);
			}
		}
		return {
			marks,
			labels,
			dropped
		};
	}
	return {
		primary,
		secondary,
		guides,
		layout
	};
}
// src/core/components/annotations.ts
function rule(vl, index, horizontal, column) {
	const id = index ? "value-line:" + index : "value-line";
	return {
		phase: "annotation",
		domains: vl.extend ? { [vl.axis ?? "primary"]: [vl.value] } : {},
		layout({ plot, scale, fontSize }) {
			const s = scale(vl.axis);
			if (vl.value < s.min || vl.value > s.max) return {};
			const at = s.map(vl.value);
			const color = vl.color ?? COLORS.ink;
			const marks = [{
				kind: "line",
				role: "value-line",
				key: id,
				seg: horizontal ? [{
					x: at,
					y: plot.top
				}, {
					x: at,
					y: bottom(plot)
				}] : [{
					x: plot.left,
					y: at
				}, {
					x: right(plot),
					y: at
				}],
				stroke: {
					color,
					weight: STROKE.axis,
					dash: "dash"
				},
				breaks: true
			}];
			if (!vl.label) return { marks };
			const m = measure(vl.label, { size: fontSize });
			const pad = em(fontSize, SPACE.pad);
			const box = (left, top, cost, align = "center") => ({
				box: rectAt(left, top, m.width, m.height),
				text: m,
				align,
				cost
			});
			const candidates = horizontal ? [
				box(at - m.width / 2, plot.top - pad - m.height, 0),
				box(at + pad, plot.top, pad, "left"),
				box(at - pad - m.width, plot.top, pad, "right")
			] : [
				box(right(plot) - m.width, at - pad - m.height, 0, "right"),
				box(right(plot) - m.width, at + pad, pad, "right"),
				box(plot.left, at - pad - m.height, 2 * pad, "left"),
				box(plot.left, at + pad, 2 * pad, "left")
			];
			return {
				marks,
				labels: [{
					id,
					text: vl.label,
					key: id,
					...column ? { role: "value-line-label" } : {},
					color,
					candidates
				}]
			};
		}
	};
}
function annotations(state, column) {
	const rules = [...state.valueLine ? [state.valueLine] : [], ...state.referenceLines ?? []];
	for (const avg of state.averageLines ?? []) {
		const index = state.series.findIndex((s) => s.name === avg.series);
		const weight = state.series.findIndex((s) => s.name === avg.weightBy);
		const cols = state.series.flatMap((s, i) => !s.type || s.type === "column" ? [i] : []);
		let total = 0, mass = 0;
		for (const c of state.columns) {
			const values = (index < 0 ? cols : [index]).map((i) => c.values[i]).filter((v) => v != null);
			const w = weight < 0 ? 1 : c.values[weight];
			if (!values.length || w == null || w <= 0) continue;
			total += values.reduce((a, b) => a + b, 0) * w;
			mass += w;
		}
		if (mass) rules.push({
			value: total / mass,
			label: avg.label ?? (avg.weightBy ? "Weighted average" : "Average"),
			color: avg.color,
			axis: state.series[index]?.axis,
			extend: true
		});
	}
	const layers = rules.map((v, i) => rule(v, i, state.orientation === "bar", column));
	state.callouts?.forEach(({ category, series, text, color }, i) => layers.push({
		phase: "annotation",
		layout({ anchor, frame, fontSize }) {
			const at = anchor(category, series);
			if (!at) return { dropped: [{
				text,
				box: frame,
				reason: `Missing callout anchor for ${series} at ${category}`
			}] };
			const id = "callout:" + i;
			const r = em(fontSize, SPACE.pad);
			const fill = color ?? COLORS.ink;
			return {
				marks: [{
					kind: "disc",
					role: "callout-point",
					key: id,
					disc: {
						...at,
						r
					},
					fill
				}],
				labels: [{
					id,
					key: id,
					text,
					role: "callout",
					priority: 1,
					color: fill,
					candidates: around({
						...at,
						r
					}, labelShapes(text, { size: fontSize }), frame, fontSize)
				}]
			};
		}
	}));
	return layers;
}
// src/core/chart/overlay.ts
/** Give every extra guide its own outer band unless the author explicitly shares a layer. */
function overlayGuides(overlays, builtins) {
	const outer = 1 + Math.max(0, ...builtins.map((g) => g.layer ?? 0));
	return [...overlays.flatMap((o) => o.guides ?? []).map((g, i) => ({
		layer: outer + i,
		...g
	})), ...builtins];
}
function applyOverlays(overlays, slots, context, marks, labels) {
	let offset = 0;
	for (const overlay of overlays) {
		const end = offset + (overlay.guides?.length ?? 0);
		const result = overlay.layout({
			...context,
			slots: slots.slice(offset, end)
		});
		marks.push(...result.marks ?? []);
		labels.push(...result.labels ?? []);
		offset = end;
	}
}
// src/core/components/series.ts
var isLine = (s) => s?.type === "line";
var isNet = (s) => s?.type === "net";
var isTable = (s) => s?.type === "table";
var NATIVE_MARKER = {
	none: "None",
	circle: "Circle",
	square: "Square",
	diamond: "Diamond",
	triangle: "Triangle"
};
var nativeMarker = (s) => NATIVE_MARKER[s.marker ?? "none"];
/** Fills each interior null with the point on the straight line between its known neighbours. */
function bridgeGaps(pts) {
	return pts.map((p, i) => {
		if (p) return p;
		const a = pts.slice(0, i).findLastIndex((q) => q !== null);
		const b = pts.findIndex((q, j) => j > i && q !== null);
		if (a < 0 || b < 0) return null;
		const [pa, pb] = [pts[a], pts[b]];
		const t = (i - a) / (b - a);
		return {
			x: pa.x + (pb.x - pa.x) * t,
			y: pa.y + (pb.y - pa.y) * t
		};
	});
}
/** A line-only chart's categories as ascending numbers, or null when any is not one. */
function numericCategories(o) {
	if (o.bar || o.order.length > 0 || o.columns.length < 2) return null;
	const xs = o.columns.map((c) => /^\s*-?\d+(\.\d+)?\s*$/.test(c.label) ? Number(c.label) : NaN);
	return xs.every((x, i) => Number.isFinite(x) && (i === 0 || x > xs[i - 1])) ? xs : null;
}
/** The runs of consecutive points a polyline draws through. */
var runs = (pts) => pts.reduce((out, p, i) => {
	if (!p) return out;
	if (i === 0 || !pts[i - 1]) out.push([]);
	out[out.length - 1].push(p);
	return out;
}, []);
/** A series' drawn marks: its line (soft) and markers (hard), keyed so its own labels may touch them. */
function seriesMarks(s, si, pts, drawLine) {
	const stroke = {
		color: s.color,
		weight: STROKE.series,
		...s.lineStyle === "dash" ? { dash: "dash" } : {}
	};
	const line = drawLine && s.lineStyle !== "none" ? runs(pts).filter((r) => r.length > 1).map((points) => ({
		kind: "path",
		role: "series-line",
		key: "line:" + si,
		points,
		stroke
	})) : [];
	const shape = s.marker && s.marker !== "none" ? s.marker : null;
	const markers = shape ? pts.flatMap((at, ci) => at ? [{
		kind: "marker",
		role: "marker",
		key: si + ":" + ci,
		at,
		shape,
		size: OFFICE.lineMarkerSize,
		color: s.color
	}] : []) : [];
	return [...line, ...markers];
}
/** A dumbbell link, capped error bar or thick football-field interval between two named series. */
function errorBarMarks(series, bars, point, n, across) {
	const index = (name) => series.findIndex((s) => s.name === name);
	const cap = OFFICE.markerSize / 2;
	return bars.flatMap((spec) => {
		const [a, b] = [index(spec.from), index(spec.to)];
		if (a < 0 || b < 0 || a === b) return [];
		const stroke = {
			color: spec.color ?? COLORS.ink,
			weight: spec.weight ?? STROKE.axis
		};
		return Array.from({ length: n }, (_x, ci) => [point(a, ci), point(b, ci)]).flatMap(([p, q]) => {
			if (!p || !q) return [];
			const bar = {
				kind: "line",
				role: "error-bar",
				seg: [p, q],
				stroke
			};
			if (spec.caps === false) return [bar];
			const w = stroke.weight;
			if (w >= cap) return [{
				kind: "rect",
				role: "error-bar",
				fill: stroke.color,
				rect: across ? rectAt(Math.min(p.x, q.x), p.y - w / 2, Math.abs(q.x - p.x), w) : rectAt(p.x - w / 2, Math.min(p.y, q.y), w, Math.abs(q.y - p.y))
			}];
			return [bar, ...[p, q].map((e) => ({
				kind: "line",
				role: "error-bar",
				seg: across ? [{
					x: e.x,
					y: e.y - cap
				}, {
					x: e.x,
					y: e.y + cap
				}] : [{
					x: e.x - cap,
					y: e.y
				}, {
					x: e.x + cap,
					y: e.y
				}],
				stroke: {
					...stroke,
					weight: Math.max(stroke.weight, STROKE.axis)
				}
			}))];
		});
	});
}
/** Series a thin error bar spans stay unnamed and unlabelled. */
var spanned = (series, bars) => new Set(bars.filter((b) => b.caps !== false && (b.weight ?? STROKE.axis) < OFFICE.markerSize / 2).flatMap((b) => [b.from, b.to]).map((n) => series.findIndex((s) => s.name === n)));
/** Which categories a series labels. */
function labelled(mode, values) {
	const at = values.flatMap((v, ci) => v == null ? [] : [ci]);
	return mode === "all" ? at : mode === "last" ? at.slice(-1) : [];
}
/** Above, below, right, left: a line's value label prefers to sit over its point. */
var LINE_DIRS = [
	{
		x: 0,
		y: -1
	},
	{
		x: 0,
		y: 1
	},
	{
		x: 1,
		y: 0
	},
	{
		x: -1,
		y: 0
	}
];
/** A point label on a line: beside its marker, else wherever the point solver finds room; the lines are soft obstacles. */
function pointSpec(id, text, at, s, fs, bounds, color = COLORS.ink, first, end = 0) {
	const r = s.marker && s.marker !== "none" ? OFFICE.lineMarkerSize / 2 : STROKE.series / 2;
	const disc = {
		...at,
		r
	};
	const shapes = labelShapes(text, { size: fs });
	return {
		id,
		text,
		key: id,
		role: "point-label",
		color,
		candidates: (first && end ? [first] : first ? [first, ...LINE_DIRS.filter((d) => d.x !== first.x || d.y !== first.y)] : LINE_DIRS).flatMap((d) => around(disc, shapes, bounds, fs, [d])).filter((c) => !c.leader && contains(bounds, c.box)),
		...end ? {} : { point: {
			at: disc,
			text: shapes[0],
			within: bounds
		} }
	};
}
/** A label override applied to a spec: hidden drops it, a moved one is fixed at its offset (with a leader if asked). */
function overridden(spec, o, anchor, recolor) {
	if (!o) return spec;
	if (o.hidden) return null;
	const home = spec.candidates[0];
	if (!home || !o.dx && !o.dy) return spec;
	const box = {
		...home.box,
		left: home.box.left + (o.dx ?? 0),
		top: home.box.top + (o.dy ?? 0)
	};
	const c = {
		x: box.left + box.width / 2,
		y: box.top + box.height / 2
	};
	const leader = o.leader ? [anchor, {
		x: c.x,
		y: Math.abs(c.y - anchor.y) > box.height / 2 ? c.y > anchor.y ? box.top : bottom(box) : c.y
	}] : void 0;
	const color = recolor?.(box);
	return {
		...spec,
		fixed: {
			...home,
			box,
			onOwn: true,
			...leader ? { leader } : {},
			...color ? { color } : {}
		}
	};
}
/** The lines' point labels, as each series asks, with the chart's label overrides applied. */
function lineLabelSpecs(o) {
	const { state } = o;
	const cols = orderedColumns(state);
	const spanSkip = spanned(state.series, state.errorBars ?? []);
	const index = (name) => state.series.findIndex((s) => s.name === name);
	const partner = new Map((state.errorBars ?? []).flatMap((e) => [[index(e.from), index(e.to)], [index(e.to), index(e.from)]]));
	const half = new Map((state.errorBars ?? []).flatMap((e) => {
		const w = e.weight ?? STROKE.axis;
		return w >= OFFICE.markerSize / 2 ? [[index(e.from), w / 2], [index(e.to), w / 2]] : [];
	}));
	const outward = (si, ci, at) => {
		const p = partner.has(si) ? o.point(partner.get(si), ci) : null;
		if (!p) return void 0;
		const [dx, dy] = [at.x - p.x, at.y - p.y];
		return Math.abs(dx) > Math.abs(dy) ? {
			x: Math.sign(dx) || 1,
			y: 0
		} : {
			x: 0,
			y: Math.sign(dy) || -1
		};
	};
	const drawn = (s, si, ci) => s.marker !== void 0 && s.marker !== "none" || s.lineStyle !== "none" && (!!o.point(si, ci - 1) || !!o.point(si, ci + 1)) || partner.has(si) && cols[ci].values[partner.get(si)] != null;
	return o.lines.flatMap((si) => {
		const s = state.series[si];
		if (spanSkip.has(si)) return [];
		return labelled(s.labels, cols.map((c) => c.values[si])).flatMap((ci) => {
			const at = o.point(si, ci);
			if (!at || o.skip?.(si, ci) || !drawn(s, si, ci)) return [];
			const ov = overrideFor(state.labels, s.name, cols[ci].label);
			const spec = overridden(pointSpec(si + ":" + ci, formatted(cols[ci].values[si], o.unitOf(si), ov), at, s, o.fs, o.bounds, COLORS.ink, outward(si, ci, at), half.get(si)), ov, at);
			return spec ? [spec] : [];
		});
	});
}
var overrideFor = (labels, series, category) => labels?.find((o) => (o.on ?? "value") === "value" && o.series === series && o.category === category);
var formatted = (v, unit, o) => o?.text ?? fmtVal(v, o?.prefix ?? unit.prefix ?? "", o?.suffix ?? unit.suffix ?? "", o?.decimals ?? unit.decimals);
/** Resolve axis ownership once, before docking. Project all geometry from the final scales. */
function prepareSeries(state, cols, lines, is100) {
	const onSec = (si) => is100 || state.series[si].axis === "secondary" && state.secondaryAxis !== false;
	const primary = [], secondary = [];
	for (const si of lines) {
		const domain = onSec(si) ? secondary : primary;
		for (const c of cols) {
			const v = c.values[si];
			if (v != null) domain.push(v);
		}
	}
	function layout(p) {
		const point = (si, ci) => {
			const v = cols[ci]?.values[si];
			const axis = onSec(si) && p.secondary ? p.secondary : p.primary;
			return v == null ? null : p.project(ci, axis.map(v));
		};
		const points = /* @__PURE__ */ new Map();
		const marks = [];
		const native = [];
		for (const si of lines) {
			const series = state.series[si];
			const raw = cols.map((_c, ci) => point(si, ci));
			const pts = state.interpolate ? bridgeGaps(raw) : raw;
			points.set(si, pts);
			marks.push(...seriesMarks(series, si, pts, true));
			if (state.orientation === "bar") continue;
			const secondary = onSec(si) && !!p.secondary;
			native.push({
				name: series.name,
				values: cols.map((c) => {
					const v = c.values[si];
					return v == null ? null : secondary ? v : p.nativeValue(v);
				}),
				color: series.color,
				secondary,
				weight: series.lineStyle === "none" ? 0 : STROKE.series,
				marker: nativeMarker(series),
				markerSize: OFFICE.lineMarkerSize,
				dash: series.lineStyle === "dash",
				smooth: series.smooth
			});
		}
		const intervals = errorBarMarks(state.series, state.errorBars ?? [], point, cols.length, state.orientation === "bar");
		const anchor = (si, ci) => cols[ci]?.values[si] == null ? void 0 : points.get(si)?.[ci] ?? void 0;
		return {
			points,
			marks,
			native,
			intervals,
			anchor
		};
	}
	return {
		onSec,
		primary,
		secondary,
		layout
	};
}
// src/core/components/lines.ts
/** A line or area chart: no columns, upright. The column chart draws the rest. */
/** A line or area chart's legend: as asked, else series names when there is more than one series. */
var lineLegend = (s) => s.legendPosition ?? (s.series.length < 2 ? "none" : "series");
var isLineChart = (s) => Boolean(s.area) || s.orientation !== "bar" && s.series.length > 0 && s.series.every(isLine);
/** A line or area chart as a scene: native series on a pinned plot, kernel axes, labels placed in one call. */
function lineScene(state, extras = []) {
	const fs = fontSizeOf(state);
	const [W, H] = [state.widthPt, state.heightPt];
	const frame = rectAt(0, 0, W, H);
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const sideMax = W * (1 - SPACE.plotShare) / 2;
	const area = Boolean(state.area);
	const cols = orderedColumns(state);
	const n = cols.length;
	const layers = planLayers(cols.map((c) => c.label), false, frame, fs, [...annotations(state, false), ...extras]);
	const series = state.series;
	const areaIdx = area ? series.flatMap((s, i) => isLine(s) || isNet(s) || isTable(s) ? [] : [i]) : [];
	const is100 = areaIdx.length > 0 && layoutOf(state) === "100%";
	const stack = state.segmentOrder === "reverse" ? areaIdx : [...areaIdx].reverse();
	const lines = series.flatMap((s, i) => isLine(s) ? [i] : []);
	const traces = prepareSeries(state, cols, lines, is100);
	const { onSec } = traces;
	const primaryValues = [...traces.primary, ...layers.primary];
	const secondaryValues = [...traces.secondary, ...layers.secondary];
	const legendPos = lineLegend(state);
	const raw = (si, ci) => cols[ci].values[si];
	const totals = cols.map((c) => areaIdx.reduce((a, si) => a + Math.max(0, c.values[si] ?? 0), 0));
	const denom = (ci) => (cols[ci].hundred ?? 0) > 0 ? cols[ci].hundred : totals[ci] || 1;
	const plotted = (si, ci) => {
		const v = Math.max(0, raw(si, ci) ?? 0);
		return is100 ? v / denom(ci) : v;
	};
	const bands = cols.map((_c, ci) => {
		const out = {};
		let base = 0;
		for (const si of stack) out[si] = {
			bot: base,
			top: base += plotted(si, ci)
		};
		return out;
	});
	const arrowsWith = (plot, yv) => is100 ? [] : cagrArrows(state, cols, xs(plot), area ? (ci) => yv(-1, totals[ci]) : null, lines, yv, fs);
	const unit = {
		prefix: state.unitPrefix ?? "",
		suffix: state.unitSuffix ?? "",
		decimals: state.decimals ?? dataDecimals(cols.flatMap((c) => c.values))
	};
	const unit2 = {
		...state.secondaryUnit,
		decimals: state.secondaryUnit?.decimals ?? dataDecimals(secondaryValues)
	};
	const pct = (v, decimals = 0) => fmtVal(v * 100, "", "%", decimals);
	const tickFmt = (u, percent) => (v, s) => percent ? pct(v, Math.max(0, s.decimals - 2)) : fmtVal(v, u.prefix ?? "", u.suffix ?? "", s.decimals);
	const brk = !area && !state.logScale && state.valueBreak ? state.valueBreak : null;
	const breakGap = em(fs, SPACE.breakGap);
	const space = em(fs, SPACE.tickSpace);
	const domainFor = (plot, primary) => {
		const len = plot.height;
		const vs = primary ? [...area ? totals : [], ...primaryValues] : secondaryValues;
		let [lo, hi] = vs.length ? [Math.min(...vs), Math.max(...vs)] : [0, 1];
		if (primary && area) lo = Math.min(lo, 0);
		const fixed = primary ? {
			min: state.axisMin,
			max: state.axisMax
		} : {
			min: state.secondaryAxisMin,
			max: state.secondaryAxisMax === void 0 ? void 0 : Math.max(state.secondaryAxisMax, hi)
		};
		const make = (k) => primary && is100 ? linear(0, 1, k, {
			min: 0,
			max: 1,
			step: state.majorUnit
		}) : primary && state.logScale && !area && lo > 0 ? log(lo, hi, fixed) : primary && brk ? broken(lo, hi, brk, k, len, breakGap) : linear(lo, hi, k, {
			zero: lo >= 0,
			...fixed,
			...primary ? { step: state.majorUnit } : {}
		});
		const ticked = () => fitTicks(make, len, () => lineHeight(fs), space);
		let d = ticked();
		for (let round = 0; primary && round < 32 && !is100 && !d.log; round++) {
			const sc = scale(d, bottom(plot), plot.top);
			const over = Math.max(0, ...arrowsWith(plot, (si, v) => sc.map(v)).map((a) => plot.top - a.top));
			if (over <= 1e-9 || fixed.max !== void 0) break;
			hi = Math.max(hi, d.max) + over * (d.max - d.min) / len;
			d = ticked();
		}
		return d;
	};
	let cache = null;
	const scales = (plot) => {
		const key = [plot.top, plot.height].join();
		if (cache?.key !== key) {
			const [r0, r1] = [bottom(plot), plot.top];
			const y2 = secondaryValues.length || lines.some(onSec) ? scale(domainFor(plot, false), r0, r1) : null;
			cache = {
				key,
				y: scale(domainFor(plot, true), r0, r1),
				y2
			};
		}
		return cache;
	};
	const yOf = (plot, si, v) => {
		const s = scales(plot);
		return (isLine(series[si]) && onSec(si) && s.y2 ? s.y2 : s.y).map(v);
	};
	const numeric = state.dateAxis ? cols.map((c) => (parseDay(c.label) - parseDay(cols[0].label)) / DAY_MS) : area ? null : numericCategories({
		bar: false,
		order: [],
		columns: cols
	});
	const xs = (plot) => cols.map((_c, i) => {
		if (area) return n > 1 ? plot.left + i * plot.width / (n - 1) : plot.left + plot.width / 2;
		const slot = plot.width / Math.max(1, n);
		const t = numeric ? (numeric[i] - numeric[0]) / (numeric[n - 1] - numeric[0]) : i / Math.max(1, n - 1);
		return n > 1 ? plot.left + slot / 2 + t * (plot.width - slot) : plot.left + plot.width / 2;
	});
	const showAxis = state.valueAxis ?? true;
	const hasSec = scales(frame).y2 !== null;
	const ySide = state.axisSide === "end" && !hasSec ? "right" : "left";
	const yAxis = axis({
		side: ySide,
		fontSize: fs,
		scaleFor: (p) => scales(p).y,
		format: tickFmt(unit, is100)
	});
	const y2Axis = axis({
		side: "right",
		fontSize: fs,
		scaleFor: (p) => scales(p).y2 ?? scales(p).y,
		format: tickFmt(unit2, false)
	});
	const under = (p) => SPACE.tick + Math.max(showAxis ? yAxis.guide.overhang(p)[1] : 0, hasSec ? y2Axis.guide.overhang(p)[1] : 0);
	const xAxis = categoryAxis({
		side: "bottom",
		texts: cols.map((c) => c.label),
		keys: cols.map((_c, i) => `category:${i}`),
		slots: (p) => slotsOf(xs(p), [p.left, right(p)]),
		fontSize: fs,
		role: "category-label",
		gap: (p) => Math.max(SPACE.tick + em(fs, SPACE.pad), area ? under(p) : 0)
	});
	const skip = spanned(series, state.errorBars ?? []);
	const cagrSpec = area ? state.cagrArrows.find((a) => a.seriesLabels) : void 0;
	const rates = new Map(cagrSpec ? stack.flatMap((si) => {
		const r = rate(cols, si, cagrSpec);
		return r === null ? [] : [[si, r]];
	}) : []);
	const named = legendPos === "series" ? [...stack, ...lines].filter((si) => !skip.has(si)) : [];
	const lastLabel = new Map(named.flatMap((si) => {
		const s = series[si];
		const ci = isLine(s) ? labelled(s.labels, cols.map((c) => c.values[si])).at(-1) : void 0;
		if (ci === void 0) return [];
		const o = overrideFor(state.labels, s.name, cols[ci].label);
		if (o?.hidden || o?.dx || o?.dy) return [];
		return [[si, {
			ci,
			text: formatted(raw(si, ci), onSec(si) && hasSec ? unit2 : unit, o)
		}]];
	}));
	const rowsAt = (size) => {
		const widest = (ts) => ts.length ? Math.max(...ts.map((t) => measure(t, { size }).width)) + gap : 0;
		const valCol = widest([...lastLabel.values()].map((l) => l.text));
		const rateCol = widest([...rates.values()].map((r) => fmtSignedPct(r)));
		const room = sideMax - gap - valCol - rateCol;
		const fits = named.map((si) => fit$1(series[si].name, { size }, room, 2));
		return {
			size,
			valCol,
			rateCol,
			ok: fits.every(Boolean) && fits.reduce((h, m) => h + m.height + pad, 0) <= H,
			names: new Map(named.map((si) => [si, measure(series[si].name, { size }, room)]))
		};
	};
	const nameRows = sizesFor(fs).map(rowsAt).find((r) => r.ok) ?? rowsAt(sizesFor(fs).at(-1));
	const { valCol, rateCol, names } = nameRows;
	const nameW = Math.max(0, ...[...names.values()].map((m) => m.width));
	const items = [...stack].reverse().concat(lines).filter((si) => !skip.has(si)).map((si) => ({
		text: series[si].name,
		color: series[si].color,
		swatch: "square"
	}));
	const flowLegend = legend(items, fs, W, true);
	const colLegend = legend(items, fs, sideMax - gap);
	const title = state.axisTitle ? measure(state.axisTitle, { size: fs }, sideMax) : null;
	const titleDrop = (p) => Math.max(showAxis ? yAxis.guide.overhang(p)[0] : 0, hasSec ? y2Axis.guide.overhang(p)[0] : 0);
	const nameGuide = {
		side: "right",
		layer: 1,
		size: () => named.length ? gap + valCol + rateCol + nameW : 0
	};
	const legendGuide = legendPos === "top" || legendPos === "bottom" ? {
		side: legendPos,
		layer: 2,
		size: () => flowLegend.height + gap
	} : {
		side: "right",
		layer: 2,
		size: () => legendPos === "right" ? gap + colLegend.width : 0
	};
	const guides = overlayGuides([layers], [
		xAxis.guide,
		...showAxis ? [yAxis.guide] : [],
		...hasSec ? [y2Axis.guide] : [],
		nameGuide,
		{
			side: "top",
			size: (p) => titleDrop(p) + (title ? title.height + pad : 0)
		},
		legendGuide
	]);
	const docked = dock(frame, guides, pad);
	const slotOf = (g) => docked.slots[guides.indexOf(g)];
	const plot = docked.plot;
	const { y, y2 } = scales(plot);
	const x = xs(plot);
	const marks = [];
	const dropped = [];
	if (state.gridlines && !is100) for (const v of y.ticks.slice(1)) marks.push({
		kind: "line",
		role: "gridline",
		seg: [{
			x: plot.left,
			y: y.map(v)
		}, {
			x: right(plot),
			y: y.map(v)
		}],
		stroke: {
			color: COLORS.grid,
			weight: STROKE.grid
		}
	});
	const trace = traces.layout({
		primary: y,
		secondary: y2,
		project: (ci, py) => ({
			x: x[ci],
			y: py
		}),
		nativeValue: (v) => y.log ? v : y.t(v)
	});
	const edgeY = (si, ci, which) => Math.max(plot.top, Math.min(bottom(plot), y.map(bands[ci][si][which])));
	const drawn = [...stack.map((si) => {
		const edge = (k) => x.map((px, ci) => ({
			x: px,
			y: edgeY(si, ci, k)
		}));
		return {
			kind: "path",
			role: "area",
			key: "area:" + si,
			obstacle: "hard",
			fill: series[si].color,
			points: [...edge("top"), ...edge("bot").reverse()]
		};
	}), ...trace.marks];
	const nativeSeries = [...stack.map((si) => ({
		name: series[si].name,
		values: cols.map((_c, ci) => plotted(si, ci)),
		color: series[si].color,
		area: true
	})), ...trace.native];
	const ends = (s) => [s.log ? s.min : s.t(s.min), s.log ? s.max : s.t(s.max)];
	const { intervals } = trace;
	if (!area) marks.push(...intervals);
	marks.push({
		kind: "native",
		role: "chart",
		plot,
		chart: {
			type: "lines",
			series: nativeSeries,
			options: {
				categories: cols.map((c) => c.label),
				edges: area,
				primary: ends(y),
				...y2 ? { secondary: ends(y2) } : {},
				...numeric ? { x: {
					values: numeric,
					...xRange(numeric, plot, x)
				} } : {},
				interpolate: state.interpolate,
				log: !!y.log
			}
		},
		drawn
	});
	const ruled = (a, b, cuts, horizontal) => {
		const at = (p) => horizontal ? p.x : p.y;
		const ends = [
			at(a),
			...cuts.flatMap((c) => [c - breakGap / 2, c + breakGap / 2]),
			at(b)
		].sort((u, v) => u - v);
		const pt = (v) => horizontal ? {
			x: v,
			y: a.y
		} : {
			x: a.x,
			y: v
		};
		return [...ends.flatMap((v, i) => i % 2 ? [] : [{
			kind: "line",
			role: "axis",
			seg: [pt(v), pt(ends[i + 1])],
			stroke: AXIS_STROKE
		}]), ...cuts.flatMap((c) => breakMarks(horizontal ? c : a.x, horizontal ? a.y : c, breakGap, horizontal))];
	};
	const base = y.min <= 0 && y.max >= 0 && !y.log ? y.map(0) : bottom(plot);
	const catCuts = (state.categoryBreaks ?? []).flatMap((l) => {
		const ci = cols.findIndex((c) => c.label === l);
		return ci > 0 ? [(x[ci - 1] + x[ci]) / 2] : [];
	});
	marks.push(...ruled({
		x: plot.left,
		y: base
	}, {
		x: right(plot),
		y: base
	}, catCuts, true));
	const catSpecs = xAxis.specs(plot);
	const avoid = catSpecs.flatMap((s) => s.candidates.map((c) => c.box));
	const axisX = ySide === "left" ? plot.left : right(plot);
	if (showAxis) {
		const cut = y.cut ? [y.mapT(y.cut.from + y.cut.gap / 2)] : [];
		marks.push(...ruled({
			x: axisX,
			y: plot.top
		}, {
			x: axisX,
			y: bottom(plot)
		}, cut, false));
		marks.push(...yAxis.marks(plot, avoid));
	}
	if (y2) {
		marks.push({
			kind: "line",
			role: "axis",
			seg: [{
				x: right(plot),
				y: plot.top
			}, {
				x: right(plot),
				y: bottom(plot)
			}],
			stroke: AXIS_STROKE
		});
		marks.push(...y2Axis.marks(plot, avoid));
	}
	if (title) {
		const left = ySide === "left" ? frame.left : W - title.width;
		marks.push(textMark(title, {
			x: left,
			y: plot.top - titleDrop(plot) - pad - title.height
		}, 0, 0, {
			color: COLORS.ink,
			align: ySide === "left" ? "left" : "right"
		}, "axis-title", "axis-title"));
	}
	if (area) marks.push(...intervals);
	const legendSlot = slotOf(legendGuide);
	if (legendPos === "top" || legendPos === "bottom" || legendPos === "right") {
		const fitted = fitEntries(legendPos === "right" ? colLegend.marks({
			x: legendSlot.left + gap,
			y: plot.top
		}) : flowLegend.marks({
			x: frame.left,
			y: legendSlot.top + (legendPos === "top" ? 0 : gap)
		}), frame, "no room for the legend");
		marks.push(...fitted.marks);
		dropped.push(...fitted.dropped);
	}
	const specs = [];
	for (const a of arrowsWith(plot, (si, v) => yOf(plot, si, v))) {
		const pill = a.marks.find((m) => m.kind === "rect");
		const onArea = pill?.kind === "rect" && drawn.some((m) => m.role === "area" && shapesOf(m).some((sh) => shapeMeetsRect(sh, pill.rect)));
		if (a.top < frame.top || onArea) {
			dropped.push({
				text: a.labels[0].text,
				box: a.labels[0].fixed.box,
				reason: "no room for the CAGR arrow under a fixed axis top"
			});
			continue;
		}
		marks.push(...a.marks);
		specs.push(...a.labels);
	}
	const extra = layers.layout({
		plot,
		primary: y,
		secondary: y2,
		centre: (i) => x[i],
		anchor(category, name) {
			const ci = cols.findIndex((c) => c.label === category);
			const si = series.findIndex((s) => s.name === name);
			if (ci < 0 || si < 0 || raw(si, ci) == null) return;
			if (stack.includes(si)) return {
				x: x[ci],
				y: edgeY(si, ci, "top")
			};
			return trace.anchor(si, ci);
		}
	}, docked.slots);
	marks.push(...extra.marks);
	specs.push(...extra.labels);
	const nameSlot = slotOf(nameGuide);
	if (named.length) {
		const anchor = (si) => {
			if (!isLine(series[si])) return (edgeY(si, n - 1, "top") + edgeY(si, n - 1, "bot")) / 2;
			return trace.points.get(si).findLast((p) => p !== null)?.y ?? null;
		};
		const rows = named.flatMap((si) => {
			const ay = anchor(si);
			return ay === null ? [] : [{
				si,
				y: ay,
				h: names.get(si).height
			}];
		});
		spread(rows, pad, frame.top, bottom(frame), clearance(fs).y);
		const x0 = nameSlot.left + gap;
		for (const r of rows) {
			const m = names.get(r.si);
			const cell = (id, role, t, left) => ({
				id,
				text: t.lines.join(" "),
				key: id,
				role,
				color: COLORS.ink,
				candidates: [{
					box: rectAt(left, r.y - t.height / 2, t.width, t.height),
					text: t,
					align: "left",
					cost: 0
				}]
			});
			specs.push(cell("name:" + r.si, "series-label", m, x0 + valCol + rateCol));
			const rt = rates.get(r.si);
			if (rt !== void 0) specs.push(cell("cagr:" + r.si, "series-cagr", measure(fmtSignedPct(rt), { size: nameRows.size }), x0 + valCol));
			const last = lastLabel.get(r.si);
			if (last) specs.push(cell(r.si + ":" + last.ci, "point-label", measure(last.text, { size: nameRows.size }), x0));
		}
	}
	const along = (f, px) => {
		const i = Math.max(0, Math.min(n - 2, x.findLastIndex((v) => v <= px)));
		const t = n > 1 ? Math.max(0, Math.min(1, (px - x[i]) / (x[i + 1] - x[i] || 1))) : 0;
		return f(i) + (f(Math.min(n - 1, i + 1)) - f(i)) * t;
	};
	const roomOver = (si, l, r) => {
		const at = [
			l,
			r,
			...x.filter((v) => v > l && v < r)
		];
		if (at.some((px) => along((ci) => y.map(bands[ci][stack.at(-1)].top), px) < plot.top - 1e-9)) return {
			top: 0,
			bot: 0
		};
		const edge = (k) => at.map((px) => along((ci) => edgeY(si, ci, k), px));
		return {
			top: Math.max(...edge("top")),
			bot: Math.min(...edge("bot"))
		};
	};
	const fits = (si, b) => {
		const e = roomOver(si, b.left, right(b));
		return e.top <= b.top + 1e-9 && e.bot >= bottom(b) - 1e-9;
	};
	const clampX = (w, px) => Math.max(plot.left + pad + w / 2, Math.min(right(plot) - pad - w / 2, px));
	const reach = em(fs, SPACE.reach);
	const over = rectAt(plot.left + pad, frame.top, plot.width - 2 * pad, H);
	const aboveStack = (ci, shapes, dirs, from, most) => around(topAt(ci), shapes, over, fs, dirs, from, most).filter((c) => contains(over, c.box));
	const UPWARD = [
		{
			x: 0,
			y: -1
		},
		{
			x: -Math.SQRT1_2,
			y: -Math.SQRT1_2
		},
		{
			x: Math.SQRT1_2,
			y: -Math.SQRT1_2
		},
		{
			x: -1,
			y: 0
		},
		{
			x: 1,
			y: 0
		}
	];
	const topAt = (ci) => ({
		x: x[ci],
		y: stack.length ? edgeY(stack.at(-1), ci, "top") : base,
		r: 0
	});
	const overTop = (v, text, px) => v - y.max > 1e-9 * Math.max(1, Math.abs(y.max)) && !!dropped.push({
		text,
		box: rectAt(px, plot.top, 0, 0),
		reason: "over the fixed axis top"
	});
	const segMode = state.segmentLabels ?? "none";
	for (const si of stack) {
		const s = series[si];
		const mode = segMode !== "none" ? "all" : s.labels;
		const color = isDark(s.color) ? COLORS.onDark : COLORS.ink;
		const outside = si === stack.at(-1) && !(state.showTotals && !is100);
		for (const ci of labelled(mode, cols.map((c) => c.values[si]))) {
			const v = raw(si, ci) ?? 0;
			if (v <= 0) continue;
			const o = overrideFor(state.labels, s.name, cols[ci].label);
			const share = pct(plotted(si, ci) * (is100 ? 1 : 1 / denom(ci)));
			const val = formatted(v, unit, o);
			const shown = is100 ? segMode === "value" ? val : segMode === "both" ? val + " (" + share + ")" : share : segMode === "percent" ? share : segMode === "both" ? val + " (" + share + ")" : val;
			const text = o?.text ?? shown;
			const anchor = {
				x: x[ci],
				y: (edgeY(si, ci, "top") + edgeY(si, ci, "bot")) / 2
			};
			if (overTop(bands[ci][si].top, text, anchor.x)) continue;
			const cell = [ci > 0 ? (x[ci - 1] + x[ci]) / 2 : plot.left, ci < n - 1 ? (x[ci] + x[ci + 1]) / 2 : right(plot)];
			const shapes = labelShapes(text, { size: fs });
			const candidates = [...shapes.flatMap((m) => {
				const out = [];
				for (let px = clampX(m.width, cell[0]); px <= clampX(m.width, cell[1]) + EPS; px += gap) {
					const e = roomOver(si, px - m.width / 2, px + m.width / 2);
					if (e.bot - e.top < m.height) continue;
					const slack = (e.bot - e.top - m.height) / 2;
					for (const dy of slack > m.height ? [
						0,
						-slack / 2,
						slack / 2
					] : [0]) {
						const c = centred({
							x: px,
							y: (e.top + e.bot) / 2 + dy
						}, m, em(fs, m.rank * LABEL_COST.shape) + Math.hypot(px - anchor.x, dy));
						out.push({
							...c,
							color
						});
					}
				}
				return out;
			}), ...outside ? aboveStack(ci, shapes, UPWARD, anchor, reach) : []];
			if (!candidates.length && !o) continue;
			const spec = overridden({
				id: si + ":" + ci,
				text,
				key: "area:" + si,
				role: "segment-label",
				color: COLORS.ink,
				candidates
			}, o, anchor, (b) => fits(si, b) ? color : COLORS.ink);
			if (spec) specs.push(spec);
		}
	}
	if (area && !is100 && state.showTotals) cols.forEach((_c, ci) => {
		const text = formatted(totals[ci], unit);
		if (overTop(totals[ci], text, x[ci])) return;
		const candidates = aboveStack(ci, labelShapes(text, { size: fs }), UPWARD, void 0, reach);
		specs.push({
			id: "total:" + ci,
			text,
			key: "total:" + ci,
			role: "total",
			priority: 1,
			color: COLORS.ink,
			candidates
		});
	});
	specs.push(...lineLabelSpecs({
		state,
		lines,
		fs,
		bounds: frame,
		point: (si, ci) => trace.points.get(si)[ci] ?? null,
		unitOf: (si) => onSec(si) && y2 ? unit2 : unit,
		skip: (si, ci) => lastLabel.get(si)?.ci === ci
	}));
	const placed = place([...catSpecs, ...specs], [...marks.flatMap((m) => m.kind === "native" ? m.drawn : [m])], frame, fs);
	marks.push(...labelMarks(placed));
	return {
		width: W,
		height: H,
		marks: breakUnder(marks, placed),
		dropped: [
			...dropped,
			...extra.dropped,
			...placed.dropped
		]
	};
}
/** The numeric x range a native XY chart pins so its points land on the scene's positions. */
function xRange(v, plot, x) {
	const k = (v.at(-1) - v[0]) / (x.at(-1) - x[0] || 1);
	return {
		min: v[0] - (x[0] - plot.left) * k,
		max: v.at(-1) + (right(plot) - x.at(-1)) * k
	};
}
/** A series' compound growth between two categories (per year where `cagrSpan` finds years), or null when it cannot be had. */
function growth(cols, si, spec, total) {
	const a = cols.findIndex((c) => c.label === spec.from);
	const b = cols.findIndex((c) => c.label === spec.to);
	if (a < 0 || b < 0 || a === b) return null;
	const v = (ci) => total ? total(ci) : cols[ci].values[si] ?? 0;
	return cagrOf(v(a), v(b), spec, Math.abs(b - a));
}
/** A series' compound growth rate between two categories, or null when it cannot be had. */
var rate = (...args) => growth(...args)?.rate ?? null;
/**
* A CAGR arrow over a line or an area's top: from one category's point to another's, lifted just clear
* of every point between, its rate in a pill at the middle and its caption above.
*/
function cagrArrows(state, cols, x, top, lines, yOf, fs) {
	const pad = em(fs, SPACE.pad);
	return state.cagrArrows.flatMap((spec, i) => {
		const si = top ? null : lines.find((l) => state.series[l].name === spec.series) ?? lines[0] ?? null;
		const r = top ? growth(cols, null, spec, (ci) => cols[ci].values.reduce((s, v, k) => s + (isLine(state.series[k]) ? 0 : Math.max(0, v ?? 0)), 0)) : si === null ? null : growth(cols, si, spec);
		if (r === null) return [];
		const [a, b] = [cols.findIndex((c) => c.label === spec.from), cols.findIndex((c) => c.label === spec.to)];
		const yAt = (ci) => top ? top(ci) : yOf(si, cols[ci].values[si] ?? 0);
		const key = "arrow:" + i;
		const text = cagrText(r);
		const m = measure(text, { size: fs });
		const pill = {
			w: m.width + 2 * em(fs, SPACE.gap),
			h: m.height + 2 * pad
		};
		const [pa, pb] = [{
			x: x[a],
			y: yAt(a)
		}, {
			x: x[b],
			y: yAt(b)
		}];
		const chord = (px) => pa.y + (pb.y - pa.y) * (px - pa.x) / (pb.x - pa.x || 1);
		const [lo, hi] = a < b ? [a, b] : [b, a];
		const clear = Math.max(0, ...x.slice(lo, hi + 1).map((px, k) => chord(px) - yAt(lo + k)));
		const lift = pad + pill.h / 2 + clear;
		const seg = [{
			x: pa.x,
			y: pa.y - lift
		}, {
			x: pb.x,
			y: pb.y - lift
		}];
		const mid = {
			x: (seg[0].x + seg[1].x) / 2,
			y: (seg[0].y + seg[1].y) / 2
		};
		const rect = rectAt(mid.x - pill.w / 2, mid.y - pill.h / 2, pill.w, pill.h);
		const marks = [{
			kind: "line",
			role: "cagr-arrow",
			key,
			obstacle: "hard",
			seg,
			stroke: {
				color: COLORS.ink,
				weight: STROKE.trend,
				arrow: true
			}
		}, {
			kind: "rect",
			role: "cagr-pill",
			key,
			rect,
			fill: COLORS.onDark,
			stroke: {
				color: COLORS.ink,
				weight: STROKE.axis
			},
			preset: "RoundRectangle",
			adjustments: [.5]
		}];
		const fixed = (id, t, mm, box) => ({
			id,
			text: t,
			key,
			color: COLORS.ink,
			candidates: [],
			fixed: {
				box,
				text: mm,
				align: "center",
				cost: 0,
				onOwn: true
			}
		});
		const labels = [fixed(key, text, m, rectAt(mid.x - m.width / 2, mid.y - m.height / 2, m.width, m.height))];
		let reach = Math.min(rect.top, ...seg.map((p) => p.y));
		if (spec.caption) {
			const c = measure(spec.caption, { size: fs });
			const box = rectAt(mid.x - c.width / 2, rect.top - c.height, c.width, c.height);
			labels.push(fixed(key + ":caption", spec.caption, c, box));
			reach = Math.min(reach, box.top);
		}
		return [{
			marks,
			labels,
			top: reach
		}];
	});
}
// src/core/components/column/decor.ts
/** The ellipse through the text box's corners. */
var pillOf = (m) => ({
	w: m.width * Math.SQRT2,
	h: m.height * Math.SQRT2
});
var arrowMark = (a, b, key, head = true) => ({
	kind: "line",
	role: "arrow",
	key,
	seg: [a, b],
	stroke: {
		color: COLORS.ink,
		weight: STROKE.trend,
		arrow: head
	}
});
/** A pill centred on the arrow from p to q, sliding along it either way when the middle is taken. */
function pillSpec(id, a, p, q, fs) {
	const cap = a.caption?.height ?? 0;
	const mid = {
		x: (p.x + q.x) / 2,
		y: (p.y + q.y) / 2
	};
	const at = {
		box: rectAt(mid.x - a.w / 2, mid.y - a.h / 2 - cap, a.w, a.h + cap),
		text: a.m,
		align: "center",
		cost: 0,
		onOwn: true
	};
	const [dx, dy] = [(q.x - p.x) / 2, (q.y - p.y) / 2];
	const step = em(fs, SPACE.gap);
	return {
		id,
		text: a.text,
		key: id,
		role: "pill",
		color: COLORS.ink,
		candidates: [...sliding(at, dx, dy, step), ...sliding(at, -dx, -dy, step)]
	};
}
/**
* The marks with placed pills added: a white ellipse with its text, its caption above. A pill's own arrow is cut
* under its caption with text clearance, as the ellipse hides it under the text.
*/
function withPills(marks, placed, pills) {
	const caps = new Map(placed.flatMap(({ spec, at }) => {
		const c = pills.get(spec.id)?.caption;
		const k = c && clearance(c.size);
		return c && k ? [[spec.key, rectAt(centre(at.box).x - c.width / 2 - k.x, at.box.top - k.y, c.width + 2 * k.x, c.height + 2 * k.y)]] : [];
	}));
	return [...marks.flatMap((m) => {
		const cap = m.kind === "line" && m.role === "arrow" ? caps.get(m.key ?? "") : void 0;
		return cap && m.kind === "line" ? cutLine(m, [cap]) : [m];
	}), ...placed.flatMap(({ spec, at }) => {
		const p = pills.get(spec.id);
		const box = rectAt(at.box.left, bottom(at.box) - p.h, at.box.width, p.h);
		const ink = {
			color: COLORS.ink,
			align: "center"
		};
		return [
			{
				kind: "rect",
				role: "pill",
				key: spec.key,
				rect: box,
				fill: COLORS.onDark,
				stroke: {
					color: COLORS.ink,
					weight: STROKE.axis
				},
				preset: "Ellipse"
			},
			textMark(p.m, centre(box), .5, .5, ink, "pill-label", spec.key),
			...p.caption ? [textMark(p.caption, {
				x: centre(box).x,
				y: at.box.top
			}, .5, 0, ink, "pill-caption", spec.key)] : []
		];
	})];
}
/**
* The cut of a broken value axis: a white band rising across each bar that spans it, ruled on both edges and
* reaching a pad past the bar. `across` maps (u, p) to the page (u along the categories, p along the values).
*/
function cutMarks(s, bars, fs, across) {
	if (!s.cut) return [];
	const { from, to } = s.cut;
	const gap = em(fs, SPACE.breakGap);
	const pad = em(fs, SPACE.pad);
	const mid = s.mapT(s.t(from) + s.cut.gap / 2);
	const dir = Math.sign(s.r1 - s.r0);
	return bars.flatMap((b) => {
		if (!(b.lo <= from && b.hi >= to)) return [];
		const [u0, u1] = [b.u0 - pad, b.u1 + pad];
		const [a, z] = [across(u0, mid), across(u1, mid + dir * gap / 2)];
		const angle = Math.atan2(z.y - a.y, z.x - a.x);
		const length = Math.hypot(z.x - a.x, z.y - a.y);
		const thick = gap / 2 * Math.abs(Math.cos(Math.atan2(gap / 2, u1 - u0)));
		const c = across((u0 + u1) / 2, mid);
		return [
			{
				kind: "rect",
				role: "cut",
				rect: rectAt(c.x - length / 2, c.y - thick / 2, length, thick),
				fill: COLORS.onDark,
				rotation: degrees(angle)
			},
			line$1(across(u0, mid), across(u1, mid + dir * gap / 2), "cut-edge"),
			line$1(across(u0, mid - dir * gap / 2), across(u1, mid), "cut-edge")
		];
	});
}
/** Category breaks: a `//` across the baseline at `p0` at each position `us`, on a white patch. */
function categoryBreakMarks(us, p0, fs, across, vertical) {
	const gap = em(fs, SPACE.breakGap);
	return us.flatMap((u) => {
		const at = across(u, p0);
		const half = gap / 2;
		return [{
			kind: "rect",
			role: "break",
			rect: vertical ? rectAt(at.x - STROKE.axis, at.y - half / 2, 2 * STROKE.axis, half) : rectAt(at.x - half / 2, at.y - STROKE.axis, half, 2 * STROKE.axis),
			fill: COLORS.onDark,
			obstacle: "none"
		}, ...breakMarks(at.x, at.y, gap, !vertical)];
	});
}
// src/core/components/column/arrows.ts
/** An arrow and its measured pill; `across` lays the pill across the value axis (bars). */
function makeArrow(key, kind, from, to, dir, text, fs, across = false, caption) {
	const style = { size: fs };
	const m = measure(text, style);
	const cap = caption ? measure(caption, style) : void 0;
	const p = pillOf(m);
	const ch = cap?.height ?? 0;
	const half = Math.max(p.w, cap?.width ?? 0) / 2;
	const [inner, outer] = across ? [half, half] : dir > 0 ? [p.h / 2, p.h / 2 + ch] : [p.h / 2 + ch, p.h / 2];
	return {
		key,
		kind,
		from,
		to,
		dir,
		text,
		m,
		...p,
		caption: cap,
		inner,
		outer
	};
}
/** The column family's arrows resolved to their ends; `inner` is the gap share of a category step. */
function columnArrows(D, fs, bar, inner) {
	if (D.is100) return [];
	const { state, cols, series } = D;
	const index = (label) => cols.findIndex((c) => c.label === label);
	const per = D.clustered ? Math.max(1, D.order.length) : 1;
	const endOf = (ci, name) => {
		const named = series.findIndex((s) => s.name === name);
		const line = named >= 0 && isLine(series[named]) ? named : D.barIdx.length ? -1 : D.lines[0] ?? -1;
		if (line >= 0) {
			const v = D.cats[ci].values[line];
			return v == null ? null : {
				ci,
				u: ci,
				value: v,
				lo: v,
				hi: v
			};
		}
		if (!D.clustered) return {
			ci,
			u: ci,
			value: cols[ci].total,
			lo: cols[ci].lo,
			hi: cols[ci].hi
		};
		const si = D.barIdx.includes(named) ? named : D.barIdx[0];
		const sg = cols[ci].segs.find((x) => x.si === si);
		return sg ? {
			ci,
			u: ci + (1 - inner) * ((sg.slot + .5) / per - .5),
			value: sg.value,
			lo: sg.lo,
			hi: sg.hi
		} : null;
	};
	const make = (kind, n, spec, text) => {
		const [i, j] = [index(spec.from), index(spec.to)];
		if (i < 0 || j < 0 || i === j) return [];
		const [a, b] = [endOf(i, spec.series), endOf(j, spec.series)];
		const t = a && b && text(a, b);
		if (!t) return [];
		const dir = a.value < 0 && b.value < 0 ? -1 : 1;
		const end = (e) => ({
			ci: e.ci,
			u: e.u,
			value: e.value,
			at: dir > 0 ? e.hi : e.lo
		});
		return [makeArrow(`${kind}${n}`, kind, end(a), end(b), dir, t, fs, bar, spec.caption)];
	};
	return [...state.diffArrows.flatMap((spec, n) => make("diff", n, spec, (a, b) => {
		const delta = b.value - a.value;
		if (spec.mode === "percent") return fmtSignedPct(a.value ? delta / Math.abs(a.value) : 0, 0);
		return (delta > 0 ? "+" : "") + D.fmt(delta);
	})), ...state.cagrArrows.flatMap((spec, n) => make("cagr", n, spec, (a, b) => {
		const g = cagrOf(a.value, b.value, spec, Math.abs(b.ci - a.ci));
		return g && cagrText(g);
	}))];
}
var span$1 = (a) => [Math.min(a.from.ci, a.to.ci), Math.max(a.from.ci, a.to.ci)];
var overlap = (a, z) => a.dir === z.dir && span$1(a)[0] <= span$1(z)[1] && span$1(z)[0] <= span$1(a)[1];
/**
* The reaches an arrow needs on its side, in the side's `dir * t` (as `fitSpan` takes them): clear of each top in its
* span and of each earlier arrow it overlaps, so a sloped CAGR line passes over a level bracket. `half` is half a
* bar's width in category steps: a sloped arrow clears a bar's corner, not just its centre.
*/
function reachesOf(n, arrows, tops, t, fs, half) {
	const a = arrows[n];
	const d = a.dir;
	const T = (v) => d * t(v);
	const [lo, hi] = span$1(a);
	const [ta, tb] = [T(a.from.at), T(a.to.at)];
	const [ua, ub] = [a.from.u, a.to.u];
	const lift = (u) => {
		if (a.kind !== "cagr") return 0;
		return Math.max(ta, tb) - (ta + (Math.min(Math.max(u, Math.min(ua, ub)), Math.max(ua, ub)) - ua) / (ub - ua) * (tb - ta));
	};
	const liftAt = (ci) => Math.max(lift(ci - half), lift(ci + half));
	const room = em(fs, SPACE.pad) + a.inner + a.outer;
	const own = tops.filter((e) => e.dir === d && e.ci >= lo && e.ci <= hi).map((e) => ({
		a: T(e.v) + liftAt(e.ci),
		b: e.ext + room
	}));
	const under = arrows.slice(0, n).flatMap((z, m) => {
		if (!overlap(a, z)) return [];
		const cols = [Math.max(lo, span$1(z)[0]), Math.min(hi, span$1(z)[1])];
		return reachesOf(m, arrows, tops, t, fs, half).flatMap((r) => cols.map((ci) => ({
			a: r.a + liftAt(ci),
			b: r.b + room
		})));
	});
	return [...own, ...under];
}
/** Every arrow's reaches, each on its side. */
function arrowReaches(arrows, tops, t, fs, half) {
	return arrows.flatMap((a, n) => reachesOf(n, arrows, tops, t, fs, half).map((r) => ({
		...r,
		dir: a.dir
	})));
}
/**
* The arrows' marks and pill labels. A value stands `base + k * t(v)` points out from the axis edge; `at(e, o)` is
* the page point at end e's position along the categories, `o` points out from the edge.
*/
function arrowMarks$1(arrows, tops, t, k, base, at, fs, half) {
	const pad = em(fs, SPACE.pad);
	const marks = [];
	const specs = [];
	const pills = /* @__PURE__ */ new Map();
	const out = (v) => base + k * t(v);
	for (const [n, a] of arrows.entries()) {
		const d = a.dir;
		const T = (v) => d * t(v);
		const level = d * (Math.max(...reachesOf(n, arrows, tops, t, fs, half).map((r) => d * base + k * r.a + r.b)) - a.outer);
		const ext = (e) => Math.max(0, ...tops.filter((x) => x.ci === e.ci && x.v === e.at && x.dir === d).map((x) => x.ext));
		let p, q;
		if (a.kind === "diff") {
			const leg = (e) => at(e, out(e.at) + d * (ext(e) + pad));
			const pts = [
				leg(a.from),
				at(a.from, level),
				at(a.to, level),
				leg(a.to)
			];
			pts.slice(1).forEach((z, m) => marks.push(arrowMark(pts[m], z, a.key, m === pts.length - 2)));
			[p, q] = [pts[1], pts[2]];
		} else {
			const top = Math.max(T(a.from.at), T(a.to.at));
			[p, q] = [at(a.from, level - d * k * (top - T(a.from.at))), at(a.to, level - d * k * (top - T(a.to.at)))];
			marks.push(arrowMark(p, q, a.key));
		}
		pills.set(a.key, a);
		specs.push(pillSpec(a.key, a, p, q, fs));
	}
	return {
		marks,
		specs,
		pills
	};
}
// src/core/components/column/frame.ts
/** The orientation: where the value axis runs and which way a positive value grows. u runs along the categories, p along the values. */
function orient(bar) {
	return {
		bar,
		/** The value axis's low edge of a plot, and the direction values grow from it. */
		edge: (p) => bar ? p.left : bottom(p),
		sign: bar ? 1 : -1,
		len: (p) => bar ? p.width : p.height,
		bandsOf: (p, n, inner) => bar ? band(n, p.top, bottom(p), inner) : band(n, p.left, right(p), inner),
		/** A box from u0..u1 along the categories and p0..p1 along the values. */
		box: (u0, u1, p0, p1) => bar ? rectAt(Math.min(p0, p1), u0, Math.abs(p1 - p0), u1 - u0) : rectAt(u0, Math.min(p0, p1), u1 - u0, Math.abs(p1 - p0)),
		pt: (u, p) => bar ? {
			x: p,
			y: u
		} : {
			x: u,
			y: p
		},
		/** The side a label stands beyond a bar's end, for a value of this sign. */
		out: (v) => bar ? v < 0 ? "left" : "right" : v < 0 ? "below" : "above",
		across: bar ? ["below", "above"] : ["right", "left"],
		/** A label's extent along the value axis. */
		extent: (m) => bar ? m.width : m.height
	};
}
var segKey = (sg) => `s${sg.si}c${sg.ci}`;
// src/core/components/column/labels.ts
/** The texts of segment labels and totals, overrides applied. */
function labelTexts(D) {
	const labels = D.state.labels;
	const segOverride = (s) => findOverride(labels, D.series[s.si]?.name, D.cols[s.ci].label);
	return {
		segOverride,
		segText: (s) => {
			const o = segOverride(s);
			return o?.hidden ? "" : o?.text ?? D.segText(s, o);
		},
		totalText: (c) => {
			const o = findOverride(labels, "total", c.label);
			const repeats = !D.is100 && c.segs.length === 1 && !o?.text;
			return D.showTotals && !o?.hidden && !repeats ? o?.text ?? D.fmtTotal(c.total) : null;
		}
	};
}
var oneLine = (text, size) => labelShapes(text, { size }).filter((m) => m.lines.length === 1);
/** Segment values: inside a stack segment or beside it; a cluster's past its bar's end at one shared size. */
function segmentSpecs(L, clusterFs) {
	const { D, O, fs, b } = L;
	const { segText, segOverride } = labelTexts(D);
	const across = (size) => (sg) => {
		const r = L.segBox(sg);
		return labelShapes(segText(sg), { size }).some((m) => m.size === size && (O.bar ? m.height <= r.height : m.width + 2 * em(size, SPACE.pad) <= r.width));
	};
	const fitting = D.clustered ? [] : D.cols.flatMap((c) => c.segs.filter((sg) => segText(sg))).filter(across(sizesFor(fs).at(-1)));
	const stackFs = sizesFor(fs).find((size) => fitting.every(across(size))) ?? fs;
	const inBand = (ci) => (c) => {
		const [lo, hi] = O.bar ? [c.box.top, bottom(c.box)] : [c.box.left, right(c.box)];
		return Math.abs(lo + hi - 2 * b.centre(ci)) / 2 + (hi - lo) / 2 <= b.step / 2;
	};
	return D.cols.flatMap((c) => c.segs.flatMap((sg) => {
		const text = segText(sg);
		if (!text) return [];
		const r = L.segBox(sg);
		const fill = D.series[sg.si].color;
		const id = segKey(sg);
		const candidates = D.clustered ? oneLine(text, fs).filter((m) => m.size <= clusterFs).map((m, k) => beside(r, m, O.out(sg.value), fs, em(fs, LABEL_COST.shape * k))) : inOrBeside(r, labelShapes(text, { size: stackFs }).filter((m) => m.size === stackFs), stackFs, O.across, isDark(fill) ? COLORS.onDark : COLORS.ink).filter(inBand(sg.ci));
		const m = measure(text, { size: stackFs });
		const home = rectAt(r.left + (r.width - m.width) / 2, r.top + (r.height - m.height) / 2, m.width, m.height);
		return withOverride({
			id,
			text,
			key: id,
			role: "segment-label",
			color: COLORS.ink,
			candidates,
			home
		}, segOverride(sg));
	}));
}
/** Each column's total beyond its outer end: up for a positive stack, down for a negative one. */
function totalSpecs(L) {
	const { D, O, fs, b } = L;
	const { totalText } = labelTexts(D);
	return D.cols.flatMap((c, ci) => {
		const text = totalText(c);
		if (text === null) return [];
		const up = D.is100 || c.total >= 0;
		const r = L.colBox(ci);
		const tip = O.bar ? {
			x: up ? right(r) : r.left,
			y: b.centre(ci),
			r: 0
		} : {
			x: b.centre(ci),
			y: up ? r.top : bottom(r),
			r: 0
		};
		const dir = O.bar ? {
			x: up ? 1 : -1,
			y: 0
		} : {
			x: 0,
			y: up ? -1 : 1
		};
		const id = `t${ci}`;
		return withOverride({
			id,
			text,
			key: id,
			role: "total",
			color: COLORS.ink,
			candidates: around(tip, oneLine(text, fs), L.frame, fs, [dir])
		}, findOverride(D.state.labels, "total", c.label));
	});
}
/**
* Series names and each series' own CAGR, level with its segment: beside the last column, or names over the first bar.
* Sized before docking, so the guide that holds them knows their extent.
*/
function seriesNames(D, state, named, fs, room) {
	const style = { size: fs };
	const gap = em(fs, SPACE.gap);
	const anchor = D.bar ? D.cols[0] : D.cols.at(-1);
	const spec = !D.bar && !D.clustered ? state.cagrArrows.find((a) => a.seriesLabels) : void 0;
	const rates = new Map(spec ? D.barIdx.flatMap((si) => {
		const r = rate(D.cats, si, spec);
		return r === null ? [] : [[si, measure(fmtSignedPct(r, 0), style)]];
	}) : []);
	const rateW = rates.size ? Math.max(...[...rates.values()].map((m) => m.width)) + gap : 0;
	const segs = anchor ? anchor.segs.filter((sg) => named || rates.has(sg.si)) : [];
	const w = D.bar ? room / Math.max(1, segs.length) : room - gap - rateW;
	const text = (sg) => named ? D.series[sg.si].name : "";
	const nameSize = sizesFor(fs).find((z) => segs.every((sg) => fit$1(text(sg), { size: z }, w, 2)?.size === z)) ?? sizesFor(fs).at(-1);
	const names = segs.map((sg) => ({
		s: sg,
		name: text(sg),
		m: measure(text(sg), { size: nameSize }, w),
		rate: rates.get(sg.si)
	}));
	/** The guide's thickness: across the names (a bar chart) or beside them. */
	const size = () => !names.length ? 0 : D.bar ? Math.max(...names.map((x) => x.m.height)) + em(fs, SPACE.pad) : gap + rateW + Math.max(...names.map((x) => x.m.width));
	return {
		anchor,
		names,
		rateW,
		size
	};
}
/**
* The names and rates spread on the axis so none overlap, each on a leader when it moved far from its segment.
* `slot` is the names' own guide slot, given when a value axis stands between them and the plot: they keep to it.
*/
function nameSpecs(L, sn, topRoom, slot) {
	const { D, fs, b, plot, frame } = L;
	const { anchor, names, rateW } = sn;
	if (!names.length || !anchor) return [];
	const bar = D.bar;
	const [pad, gap] = [em(fs, SPACE.pad), em(fs, SPACE.gap)];
	const ci = D.cols.indexOf(anchor);
	const want = names.map((x) => {
		const r = L.segBox(x.s);
		return {
			y: bar ? r.left + r.width / 2 : r.top + r.height / 2,
			h: bar ? x.m.width : Math.max(x.m.height, x.rate?.height ?? 0)
		};
	});
	const got = want.map((w) => ({ ...w }));
	spread([...got].sort((a, z) => a.y - z.y), bar ? clearance(fs).x : pad, bar ? frame.left : plot.top + topRoom, bar ? right(frame) : bottom(plot), bar ? clearance(fs).x : clearance(fs).y);
	const x0 = Math.max(b.start(ci) + b.width, slot ? slot.left : -1e400) + gap;
	const above = (h) => Math.min(b.start(ci), slot ? bottom(slot) : 1e400) - pad - h;
	return names.flatMap((x, k) => {
		const y = got[k].y;
		const r = L.segBox(x.s);
		const far = Math.abs(y - want[k].y) > em(fs, SPACE.near);
		const leader = (box) => bar ? [{
			x: want[k].y,
			y: r.top
		}, {
			x: y,
			y: bottom(box)
		}] : [{
			x: right(r),
			y: want[k].y
		}, {
			x: box.left,
			y
		}];
		const cell = (id, text, m, box, first) => ({
			id,
			text,
			key: segKey(x.s),
			role: id.startsWith("rate") ? "series-cagr" : "series-name",
			color: COLORS.ink,
			candidates: [{
				box,
				text: m,
				align: bar ? "center" : "left",
				cost: 0,
				...far && first ? { leader: leader(box) } : {}
			}]
		});
		const out = [];
		if (x.rate) out.push(cell(`rate${x.s.si}`, x.rate.lines.join(" "), x.rate, rectAt(x0, y - x.rate.height / 2, x.rate.width, x.rate.height), true));
		if (x.name) {
			const box = bar ? rectAt(y - x.m.width / 2, above(x.m.height), x.m.width, x.m.height) : rectAt(x0 + rateW, y - x.m.height / 2, x.m.width, x.m.height);
			out.push(cell(`name${x.s.si}`, x.name, x.m, box, !x.rate));
		}
		return out;
	});
}
/** Category names turned a quarter under the columns, each centred on its band: read upward (270) or downward (90). */
function turnedCategories(texts, angle, fs, slots) {
	const pad = em(fs, SPACE.pad);
	const longest = Math.max(0, ...texts.map((t) => t == null ? 0 : measure(t, { size: fs }).width));
	const guide = {
		side: "bottom",
		size: () => longest ? pad + longest : 0
	};
	const specs = (plot) => slots(plot).flatMap(([a, z], i) => {
		const text = texts[i];
		if (text == null) return [];
		const m = fit$1(text, { size: fs }, 1e400, 1, z - a);
		const box = m && rectAt((a + z) / 2 - m.height / 2, bottom(plot) + pad, m.height, m.width);
		const align = angle === 90 ? "left" : "right";
		return [{
			id: `cat${i}`,
			text,
			key: `cat${i}`,
			role: "category",
			color: COLORS.ink,
			candidates: m && box ? [{
				box,
				text: m,
				align,
				cost: 0,
				rotation: angle
			}] : []
		}];
	});
	return {
		guide,
		specs
	};
}
// src/core/components/column/table.ts
function dataTable(D, fs, room) {
	const style = { size: fs };
	const pad = em(fs, SPACE.pad);
	const rowH = lineHeight(fs) + pad;
	const oneSize = (items) => {
		const size = sizesFor(fs).find((z) => items.every((it) => fit$1(it.text, { size: z }, it.width)?.size === z));
		return (it) => size === void 0 ? fit$1(it.text, style, it.width) : fit$1(it.text, { size }, it.width);
	};
	const names = D.tables.map((si) => ({
		text: D.series[si].name,
		width: room - pad
	}));
	const nameFit = oneSize(names);
	const rows = D.tables.map((si, k) => ({
		si,
		name: names[k].text,
		m: nameFit(names[k])
	}));
	const rowsGuide = {
		side: "bottom",
		layer: 1,
		size: () => rows.length ? rows.length * rowH : 0
	};
	const namesGuide = {
		side: "left",
		size: () => rows.length ? pad + Math.max(0, ...rows.map((r) => r.m?.width ?? 0)) : 0
	};
	/** The rule over the rows and each cell as a fixed-spot label; `slot` is the rows guide's band. */
	const draw = (L, slot) => {
		if (!rows.length) return {
			marks: [],
			specs: []
		};
		const { plot, b } = L;
		const marks = [line$1({
			x: plot.left - namesGuide.size(plot),
			y: slot.top
		}, {
			x: right(plot),
			y: slot.top
		}, "table-rule", {
			color: COLORS.hairline,
			weight: STROKE.leader
		})];
		const text = (si, v) => {
			const unit = D.series[si].unit;
			return unit ? fmtVal(v, unit.prefix ?? "", unit.suffix ?? "", unit.decimals ?? D.unit.decimals) : D.fmt(v);
		};
		const cellFit = oneSize(rows.flatMap((r) => D.cats.flatMap((c) => c.values[r.si] == null ? [] : [{
			text: text(r.si, c.values[r.si]),
			width: b.step - pad
		}])));
		return {
			marks,
			specs: rows.flatMap((r, k) => {
				const top = slot.top + k * rowH + pad / 2;
				const cell = (id, text, box, m, align, role = "table-cell") => ({
					id,
					text,
					key: id,
					role,
					color: COLORS.ink,
					candidates: m ? [{
						box: box(m.width, m.height),
						text: m,
						align,
						cost: 0
					}] : []
				});
				return [cell(`row${r.si}`, r.name, (w, h) => rectAt(plot.left - pad - w, top, w, h), r.m, "right", "table-name"), ...D.cats.flatMap((c, ci) => {
					const v = c.values[r.si];
					if (v == null) return [];
					const t = text(r.si, v);
					return [cell(`row${r.si}c${ci}`, t, (w, h) => rectAt(b.centre(ci) - w / 2, top, w, h), cellFit({
						text: t,
						width: b.step - pad
					}), "center")];
				})];
			})
		};
	};
	return {
		guides: [rowsGuide, namesGuide],
		draw
	};
}
// src/core/components/column/data.ts
var sum$2 = (xs) => xs.reduce((a, v) => a + v, 0);
/**
* Where the chart puts its legend, and the places it can: series names need a free end, which a cluster has not;
* a bar chart's right side holds its totals. Line and area charts take any.
*/
function legendOf(state) {
	if (isLineChart(state)) return {
		at: lineLegend(state),
		offered: [
			"top",
			"bottom",
			"right",
			"series",
			"none"
		]
	};
	const bars = state.series.filter((s) => !isLine(s) && !isNet(s) && !isTable(s)).length;
	const lines = state.series.some(isLine);
	const clustered = layoutOf(state) === "clustered";
	const bar = state.orientation === "bar";
	const asked = state.legendPosition ?? (bars < 2 ? "none" : lines ? "right" : "series");
	const free = asked === "series" && clustered ? "right" : asked;
	return {
		at: free === "right" && bar ? "top" : free,
		offered: [
			"top",
			"bottom",
			...bar ? [] : ["right"],
			...clustered ? [] : ["series"],
			"none"
		]
	};
}
function columnData(state) {
	const layout = layoutOf(state);
	const series = state.series;
	const barIdx = series.flatMap((s, i) => isLine(s) || isNet(s) || isTable(s) ? [] : [i]);
	const is100 = layout === "100%" && barIdx.length > 0;
	const clustered = layout === "clustered";
	const bar = state.orientation === "bar";
	const cats = orderedColumns(state);
	const order = state.segmentOrder === "reverse" !== (clustered || bar) ? barIdx : [...barIdx].reverse();
	const lines = series.flatMap((s, i) => isLine(s) ? [i] : []);
	const nets = series.flatMap((s, i) => isNet(s) ? [i] : []);
	const tables = bar ? [] : series.flatMap((s, i) => isTable(s) ? [i] : []);
	const value = (ci, si) => cats[ci].values[si] ?? null;
	const cols = cats.map((c, ci) => {
		const vs = order.map((si) => value(ci, si) ?? 0);
		const positive = sum$2(vs.map((v) => Math.max(0, v)));
		const denom = is100 ? c.hundred && c.hundred > 0 ? c.hundred : positive : clustered ? positive : sum$2(vs.map(Math.abs));
		let [up, down] = [0, 0];
		const segs = order.flatMap((si, slot) => {
			const v = value(ci, si);
			if (!v) return [];
			if (clustered) return [{
				si,
				ci,
				value: v,
				lo: Math.min(0, v),
				hi: Math.max(0, v),
				slot
			}];
			if (is100) {
				if (v < 0 || !denom) return [];
				const h = v / denom;
				return [{
					si,
					ci,
					value: v,
					lo: up,
					hi: up += h,
					slot: 0
				}];
			}
			return v > 0 ? [{
				si,
				ci,
				value: v,
				lo: up,
				hi: up += v,
				slot: 0
			}] : [{
				si,
				ci,
				value: v,
				lo: down += v,
				hi: down - v,
				slot: 0
			}];
		});
		const lo = Math.min(0, ...segs.map((s) => s.lo));
		const hi = Math.max(0, ...segs.map((s) => s.hi));
		return {
			label: c.label,
			segs,
			lo,
			hi,
			total: is100 ? c.hundred ?? positive : sum$2(vs),
			denom
		};
	});
	const decimals = state.decimals ?? dataDecimals(cats.flatMap((c) => c.values));
	const unit = {
		prefix: state.unitPrefix ?? "",
		suffix: state.unitSuffix ?? "",
		decimals
	};
	const fmt = (v, o) => fmtVal(v, o?.prefix ?? state.unitPrefix ?? "", o?.suffix ?? state.unitSuffix ?? "", o?.decimals ?? decimals);
	const hundredDecimals = state.decimals ?? dataDecimals(cols.map((c) => c.total));
	const fmtTotal = (v) => is100 ? fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", hundredDecimals) : fmt(v);
	const asked = state.segmentLabels ?? (is100 ? "percent" : "value");
	const mode = asked === "percent" && !is100 && barIdx.length === 1 ? "value" : asked;
	/** A series' segment labels: the chart's, or its own Add Labels when the chart shows none. */
	const modeOf = (si) => mode === "none" && series[si]?.labels === "all" ? is100 ? "percent" : "value" : mode;
	const segText = (s, o) => {
		const d = cols[s.ci].denom;
		const pct = `${d > 0 ? Math.round(s.value / d * 100) : 0}%`;
		const m = modeOf(s.si);
		return m === "none" ? "" : m === "percent" ? pct : m === "value" ? fmt(s.value, o) : `${fmt(s.value, o)} (${pct})`;
	};
	return {
		state,
		layout,
		is100,
		clustered,
		bar,
		series,
		cats,
		cols,
		order,
		barIdx,
		lines,
		nets,
		tables,
		unit,
		fmt,
		fmtTotal,
		segText,
		showTotals: !clustered && barIdx.length > 0 && (state.showTotals ?? layout === "stacked") && !(barIdx.length === 1 && mode === "value") && !(is100 && cols.every((c) => c.total === cols[0].total))
	};
}
// src/core/components/column/scene.ts
/** The chart laid out: its scene, and the geometry connectors attach to. */
function columnLayout(state, extras = []) {
	const D = columnData(state);
	const { cols, bar } = D;
	const O = orient(bar);
	const fs = fontSizeOf(state);
	const style = { size: fs };
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const [W, H] = [state.widthPt, state.heightPt];
	const frame = rectAt(0, 0, W, H);
	const layers = planLayers(cols.map((c) => c.label), bar, frame, fs, [...annotations(state, true), ...extras]);
	const sideMax = W * (1 - SPACE.plotShare) / 2;
	const n = Math.max(1, cols.length);
	const g = state.gapWidth == null ? null : Math.max(0, state.gapWidth) / 100;
	const inner = g === null ? SPACE.bandGap : g / (1 + g);
	const per = D.clustered ? Math.max(1, D.order.length) : 1;
	const bandsFor = (p) => O.bandsOf(p, n, inner);
	const segSpan = (b, s) => {
		const w = b.width / per;
		const u = b.start(s.ci) + s.slot * w;
		return [u, u + w];
	};
	const { segText, totalText } = labelTexts(D);
	const totals = cols.flatMap((c, ci) => {
		const t = totalText(c);
		if (t === null) return [];
		const up = D.is100 || c.total >= 0;
		return [{
			ci,
			v: up ? c.hi : c.lo,
			dir: up ? 1 : -1,
			ext: O.extent(measure(t, style)) + pad
		}];
	});
	const clusterSegs = D.clustered ? cols.flatMap((c) => c.segs.filter((sg) => segText(sg))) : [];
	const clusterSize = (across) => sizesFor(fs).find((size) => clusterSegs.every((sg) => (bar ? lineHeight(size) : lineWidth(segText(sg), { size })) <= across)) ?? sizesFor(fs).at(-1);
	const index = (name) => D.series.findIndex((sr) => sr.name === name);
	const barEnds = (state.errorBars ?? []).flatMap((e) => {
		const pair = [index(e.from), index(e.to)];
		if (pair.some((si) => si < 0 || !D.series[si].labels || D.series[si].labels === "none")) return [];
		return D.cats.flatMap((c, ci) => {
			const [a, z] = pair.map((si) => c.values[si]);
			if (a == null || z == null) return [];
			return [Math.min(a, z), Math.max(a, z)].map((v, i) => ({
				ci,
				v,
				dir: i ? 1 : -1,
				ext: O.extent(measure(D.fmt(v), style)) + pad
			}));
		});
	});
	const clusterEnds = (size) => clusterSegs.map((sg) => ({
		ci: sg.ci,
		v: sg.value < 0 ? sg.lo : sg.hi,
		dir: sg.value < 0 ? -1 : 1,
		ext: O.extent(measure(segText(sg), { size })) + pad
	}));
	const traces = prepareSeries(state, D.cats, D.lines, D.is100);
	const { onSec } = traces;
	const primary = [...traces.primary, ...layers.primary];
	const hasBars = D.barIdx.length > 0;
	const netVals = D.nets.flatMap((si) => D.cats.flatMap((c) => c.values[si] == null ? [] : [c.values[si]]));
	const priVals = [
		...hasBars ? cols.flatMap((c) => [c.lo, c.hi]) : [],
		...primary,
		...netVals
	];
	const arrows = columnArrows(D, fs, bar, inner);
	const barHalf = (1 - inner) / 2;
	const pointsOf = (si) => {
		const shown = new Set(labelled(D.series[si].labels, D.cats.map((c) => c.values[si])));
		return D.cats.flatMap((c, ci) => c.values[si] == null ? [] : [1, -1].map((dir) => ({
			ci,
			v: c.values[si],
			ext: shown.has(ci) ? lineHeight(fs) + pad : 0,
			dir
		})));
	};
	const topsFor = (size) => [
		...cols.flatMap((c, ci) => [c, ...c.segs].flatMap((x) => [{
			ci,
			v: x.hi,
			ext: 0,
			dir: 1
		}, {
			ci,
			v: x.lo,
			ext: 0,
			dir: -1
		}])),
		...[...totals, ...clusterEnds(size)].map((e) => ({
			ci: e.ci,
			v: e.v,
			ext: e.ext,
			dir: e.dir > 0 ? 1 : -1
		})),
		...[...D.lines.filter((si) => !onSec(si)), ...D.nets].flatMap(pointsOf)
	];
	const hundred = D.is100 && !bar && state.hundredMarker !== false && cols.length ? measure("100%", style) : null;
	const lo = priVals.length ? Math.min(...priVals) : 0;
	const hi = Math.max(lo + EPS, state.axisMax ?? lo, ...priVals);
	const isLog = !!state.logScale && !D.is100 && (D.clustered || D.order.length < 2) && cols.every((c) => c.segs.every((sg) => sg.value > 0)) && primary.every((v) => v > 0) && hi > 0;
	const logLo = Math.min(hi, ...cols.flatMap((c) => c.segs.map((sg) => sg.hi)), ...primary);
	const cut = state.valueBreak;
	const cutOk = !isLog && !D.is100 && !!cut && cut.to > cut.from && cut.from >= Math.max(0, lo) && cut.to < hi;
	const v2 = [...traces.secondary, ...layers.secondary];
	const showAxis = state.valueAxis ?? (!hasBars || v2.length > 0);
	const ticked = showAxis || !!state.gridlines;
	const unit2 = {
		...state.secondaryUnit,
		decimals: state.secondaryUnit?.decimals ?? dataDecimals(v2)
	};
	const tickText = (v, d) => D.is100 ? fmtVal(v * 100, "", "%", Math.max(0, d.decimals - 2)) : fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", d.decimals);
	const tickText2 = (v, d) => fmtVal(v, unit2.prefix ?? "", unit2.suffix ?? "", d.decimals);
	const extentOf = (text) => (d) => bar ? Math.max(0, ...d.ticks.map((v) => lineWidth(text(v, d), style))) : lineHeight(fs);
	const space = em(fs, SPACE.tickSpace);
	const clamped = (d) => ({
		...d,
		t: (v) => Math.log10(Math.max(v, d.min))
	});
	const make = (len) => (k) => isLog ? clamped(log(logLo, hi, { max: state.axisMax })) : cutOk ? broken(lo, hi, cut, k, len, em(fs, SPACE.breakGap)) : linear(lo, hi, k, {
		zero: true,
		min: hasBars ? void 0 : state.axisMin,
		max: state.axisMax == null ? void 0 : hi,
		step: state.majorUnit
	});
	const domainFor = (len) => ticked ? fitTicks(make(len), len, extentOf(tickText), space) : isLog ? make(len)(1) : cutOk ? {
		...make(len)(1),
		min: lo,
		max: hi
	} : {
		min: lo,
		max: hi,
		ticks: [],
		decimals: 0,
		t: (v) => v
	};
	const hi2 = Math.max(state.secondaryAxisMax ?? -1e400, ...v2);
	const domain2 = (len) => v2.length ? fitTicks((k) => linear(Math.min(...v2), hi2, k, {
		zero: true,
		min: state.secondaryAxisMin,
		max: state.secondaryAxisMax == null ? void 0 : hi2
	}), len, extentOf(tickText2), space) : null;
	let cache = null;
	const fitOf = (p) => {
		const key = [
			p.left,
			p.top,
			p.width,
			p.height
		].join();
		if (cache?.key === key) return cache;
		const size = clusterSize(bandsFor(p).width / per);
		let [len, d, k, base, arrowsFit] = [
			O.len(p),
			domainFor(O.len(p)),
			0,
			0,
			true
		];
		for (let round = 0; round < 32; round++) {
			d = domainFor(len);
			const ends = (dir) => [d.min, d.max].map((v) => ({
				a: dir * d.t(v),
				b: 0
			}));
			const [fwd, back] = [ends(1), ends(-1)];
			for (const e of [
				...totals,
				...clusterEnds(size),
				...barEnds
			]) (e.dir > 0 ? fwd : back).push({
				a: e.dir * d.t(e.v),
				b: e.ext
			});
			if (hundred) fwd.push({
				a: d.t(1),
				b: hundred.height / 2
			});
			const reach = arrowReaches(arrows, topsFor(size), d.t, fs, barHalf);
			const tiers = [
				[[...back, ...reach.filter((r) => r.dir < 0)], [...fwd, ...reach.filter((r) => r.dir > 0)]],
				[back, fwd],
				[ends(-1), ends(1)]
			];
			const found = tiers.findIndex(([b, f]) => fitSpan(b, f, O.len(p)) > 0);
			const tier = found < 0 ? tiers.length - 1 : found;
			const [bk, fw] = tiers[tier];
			arrowsFit = tier === 0;
			k = fitSpan(bk, fw, O.len(p));
			base = Math.max(...bk.map((r) => r.a * k + r.b));
			const next = k * (d.t(d.max) - d.t(d.min));
			if (!d.cut || Math.abs(next - len) < .5) break;
			len = next;
		}
		const at = (v) => O.edge(p) + O.sign * (base + k * d.t(v));
		const d2 = domain2(len);
		cache = {
			key,
			s: scale(d, at(d.min), at(d.max)),
			s2: d2 && scale(d2, at(d.min), at(d.max)),
			size,
			k,
			base,
			t: d.t,
			tops: topsFor(size),
			arrowsFit
		};
		return cache;
	};
	const catTexts = cols.map((c) => {
		const o = findOverride(state.labels, void 0, c.label, "category");
		return o?.hidden ? null : o?.text ?? c.label;
	});
	const catSlots = (p) => cols.map((_c, i) => bandsFor(p).slot(i));
	const angle = state.categoryLabelAngle;
	const categories = !bar && angle ? turnedCategories(catTexts, angle, fs, catSlots) : categoryAxis({
		side: bar ? "left" : "bottom",
		texts: catTexts,
		slots: catSlots,
		fontSize: fs,
		gap: em(fs, SPACE.pad) + (D.lines.some((si) => (D.series[si].marker ?? "none") !== "none") ? OFFICE.lineMarkerSize / 2 : 0),
		role: "category",
		...bar ? {
			maxWidth: sideMax,
			align: "near"
		} : {}
	});
	const hasSec = fitOf(frame).s2 !== null;
	const end = state.axisSide === "end" && !hasSec;
	const valueAxis = axis({
		side: bar ? end ? "top" : "bottom" : end ? "right" : "left",
		scaleFor: (p) => fitOf(p).s,
		format: (v, s) => tickText(v, s),
		fontSize: fs,
		ticks: state.tickMarks !== false
	});
	const secondAxis = axis({
		side: bar ? "top" : "right",
		scaleFor: (p) => fitOf(p).s2 ?? fitOf(p).s,
		format: tickText2,
		fontSize: fs,
		ticks: state.tickMarks !== false
	});
	const legendPos = legendOf(state).at;
	const visual = !bar && !D.clustered ? [...D.order].reverse() : D.order;
	const unnamed = spanned(D.series, state.errorBars ?? []);
	const items = [
		...visual,
		...D.lines.filter((si) => !unnamed.has(si)),
		...D.nets
	].map((si) => ({
		text: D.series[si].name,
		color: D.series[si].color,
		swatch: "square"
	}));
	const key = legendPos === "right" ? legend(items, fs, sideMax - gap) : legend(items, fs, W, true);
	const sn = seriesNames(D, state, legendPos === "series", fs, bar ? W : sideMax);
	const table = dataTable(D, fs, sideMax);
	const hundredW = hundred ? pad + em(fs, SPACE.near) + pad + hundred.width : 0;
	const title = state.axisTitle ? measure(state.axisTitle, style, sideMax) : null;
	const overTop = (p) => bar ? 0 : Math.max(showAxis ? valueAxis.guide.overhang(p)[0] : 0, hasSec ? secondAxis.guide.overhang(p)[0] : 0);
	const keyOnTop = legendPos === "top" && items.length > 0;
	const titleGuide = {
		side: "top",
		layer: 2,
		size: (p) => title ? title.height + pad + (keyOnTop ? 0 : overTop(p)) : 0
	};
	const snGuide = bar ? {
		side: "top",
		layer: 1,
		size: sn.size
	} : {
		side: "right",
		layer: 1,
		size: () => Math.max(hundredW, sn.size())
	};
	const builtins = [
		categories.guide,
		...showAxis ? [valueAxis.guide] : [],
		...hasSec ? [secondAxis.guide] : [],
		titleGuide,
		snGuide,
		legendPos === "right" ? {
			side: "right",
			layer: 1,
			size: () => gap + key.width
		} : {
			side: legendPos === "bottom" ? "bottom" : "top",
			layer: legendPos === "bottom" && D.tables.length ? 2 : 1,
			size: (p) => keyOnTop ? key.height + gap + overTop(p) : legendPos === "bottom" ? key.height + gap : 0
		}
	];
	const legendGuide = builtins.at(-1);
	const guides = overlayGuides([layers], [...builtins, ...table.guides]);
	const { plot, slots } = dock(frame, guides, pad);
	const { s, s2, size: clusterFs, k, base, t, tops, arrowsFit } = fitOf(plot);
	const b = bandsFor(plot);
	const segBox = (sg) => {
		const [u0, u1] = segSpan(b, sg);
		return O.box(u0, u1, s.map(sg.lo), s.map(sg.hi));
	};
	const colBox = (ci) => O.box(b.start(ci), b.start(ci) + b.width, s.map(cols[ci].lo), s.map(cols[ci].hi));
	const marks = [];
	const dropped = [];
	const [u0, u1] = bar ? [plot.top, bottom(plot)] : [plot.left, right(plot)];
	if (state.gridlines && !D.is100) for (const v of s.ticks.filter((v) => v !== 0)) marks.push({
		...line$1(O.pt(u0, s.map(v)), O.pt(u1, s.map(v)), "gridline", {
			color: COLORS.grid,
			weight: STROKE.grid
		}),
		obstacle: "none"
	});
	const fillOf = (sg) => D.series[sg.si].color;
	const drawn = cols.flatMap((c) => c.segs.map((sg) => ({
		kind: "rect",
		role: "bar",
		key: segKey(sg),
		rect: segBox(sg),
		fill: fillOf(sg)
	})));
	const [p0, p1] = bar ? [plot.left, right(plot)] : [bottom(plot), plot.top];
	const foot = s.t(0);
	const native = (t) => t - foot;
	const trace = traces.layout({
		primary: s,
		secondary: s2,
		project: (ci, p) => O.pt(b.centre(ci), p),
		nativeValue: (v) => s.t(v) - foot
	});
	const { points: linePts, marks: lineMarks } = trace;
	if (hasBars || !bar) marks.push({
		kind: "native",
		role: "bars",
		plot,
		chart: {
			type: "bars",
			categories: cols.map((c) => c.label),
			series: D.order.map((si) => ({
				name: D.series[si].name,
				color: D.series[si].color,
				values: cols.map((c) => {
					const sg = c.segs.find((x) => x.si === si);
					return sg ? Math.sign(sg.value) * (s.t(sg.hi) - s.t(sg.lo)) : 0;
				})
			})),
			options: {
				type: `${bar ? "Bar" : "Column"}${D.clustered ? "Clustered" : "Stacked"}`,
				min: native(s.invertT(p0)),
				max: native(s.invertT(p1)),
				gapWidth: inner / (1 - inner) * per * 100,
				reverseCategories: bar,
				interpolate: state.interpolate,
				...bar ? {} : {
					lines: trace.native,
					...s2 ? { secondary: [s2.invertT(p0), s2.invertT(p1)] } : {}
				}
			}
		},
		drawn: bar ? drawn : [...drawn, ...lineMarks]
	});
	marks.push(...cutMarks(s, cols.map((c, ci) => ({
		u0: b.start(ci),
		u1: b.start(ci) + b.width,
		lo: c.lo,
		hi: c.hi
	})), fs, O.pt));
	const breaks = (state.categoryBreaks ?? []).map((l) => cols.findIndex((c) => c.label === l)).filter((i) => i > 0);
	marks.push(...categoryBreakMarks(breaks.map((i) => b.start(i) - (b.step - b.width) / 2), s.map(0), fs, O.pt, bar));
	marks.push(...trace.intervals);
	if (bar) marks.push(...lineMarks);
	const half = (b.step - b.width) / 2;
	for (const si of D.nets) {
		const sr = D.series[si];
		const join = sr.netJoin ?? "none";
		const stroke = {
			color: sr.color,
			weight: STROKE.series,
			...(sr.lineStyle ?? "dash") === "dash" ? { dash: "dash" } : {}
		};
		const levels = cols.map((_c, ci) => {
			const v = D.cats[ci].values[si];
			const out = join === "step" ? half : 0;
			return v == null ? null : {
				a0: b.start(ci) - (ci ? out : 0),
				a1: b.start(ci) + b.width + (ci < n - 1 ? out : 0),
				p: s.map(v)
			};
		});
		levels.forEach((l, ci) => {
			if (!l) return;
			marks.push(line$1(O.pt(l.a0, l.p), O.pt(l.a1, l.p), "net", stroke, `net${si}`));
			const nx = levels[ci + 1];
			if (nx && join !== "none") marks.push(line$1(O.pt(l.a1, l.p), O.pt(nx.a0, nx.p), "net", stroke, `net${si}`));
		});
	}
	if (state.showConnectors && !D.clustered) cols.slice(1).forEach((c, k0) => {
		for (const sg of c.segs) {
			const prev = cols[k0].segs.find((x) => x.si === sg.si && Math.sign(x.value) === Math.sign(sg.value));
			const edge = (x) => s.map(x.value < 0 ? x.lo : x.hi);
			if (prev) marks.push(line$1(O.pt(b.start(k0) + b.width, edge(prev)), O.pt(b.start(k0 + 1), edge(sg)), "connector", {
				color: COLORS.muted,
				weight: STROKE.leader,
				dash: "dash"
			}));
		}
	});
	const shown = arrowsFit ? arrows : [];
	dropped.push(...arrows.filter((a) => !shown.includes(a)).map((a) => ({
		text: a.text,
		box: plot,
		reason: "no room for the arrow"
	})));
	const arrowed = arrowMarks$1(shown, tops, t, k, base, (e, o) => O.pt(b.centre(0) + e.u * b.step, O.edge(plot) + O.sign * o), fs, barHalf);
	marks.push(...arrowed.marks);
	const hundredAt = hundred && {
		x: b.start(n - 1) + b.width + pad,
		y: s.map(1)
	};
	if (hundredAt) marks.push(arrowMark({
		x: hundredAt.x + em(fs, SPACE.near),
		y: hundredAt.y
	}, hundredAt, "hundred"));
	const zero = s.map(Math.min(Math.max(0, s.min), s.max));
	marks.push({
		...line$1(O.pt(u0, zero), O.pt(u1, zero), "baseline"),
		obstacle: "hard"
	});
	if (showAxis) marks.push(...valueAxis.marks(plot));
	if (hasSec) marks.push(...secondAxis.marks(plot));
	if (title) {
		const x = (bar ? end : !end) ? plot.left : right(plot);
		const ax = x === plot.left ? 0 : 1;
		marks.push(textMark(title, {
			x,
			y: slots[guides.indexOf(titleGuide)].top
		}, ax, 0, {
			color: COLORS.ink,
			align: ax ? "right" : "left"
		}, "axis-title"));
	}
	if (items.length && (legendPos === "right" || legendPos === "top" || legendPos === "bottom")) {
		const slot = slots[guides.indexOf(legendGuide)];
		const at = legendPos === "right" ? {
			x: slot.left + gap,
			y: plot.top
		} : {
			x: plot.left,
			y: legendPos === "top" ? slot.top : slot.top + gap
		};
		const entries = fitEntries(key.marks(at), frame, "no room in the legend");
		marks.push(...entries.marks);
		dropped.push(...entries.dropped);
	}
	const L = {
		D,
		O,
		fs,
		frame,
		plot,
		b,
		s,
		segBox,
		colBox
	};
	const specs = [...segmentSpecs(L, clusterFs), ...totalSpecs(L)];
	specs.push(...categories.specs(plot), ...arrowed.specs);
	if (hundred && hundredAt) {
		const box = rectAt(hundredAt.x + em(fs, SPACE.near) + pad, hundredAt.y - hundred.height / 2, hundred.width, hundred.height);
		specs.push({
			id: "hundred",
			text: "100%",
			key: "hundred",
			role: "hundred-marker",
			color: COLORS.ink,
			candidates: [{
				box,
				text: hundred,
				align: "left",
				cost: 0
			}]
		});
	}
	const lineSpecs = lineLabelSpecs({
		state,
		lines: [...D.lines, ...D.nets],
		fs,
		bounds: bar ? rectAt(plot.left, frame.top, right(frame) - plot.left, frame.height) : rectAt(frame.left, frame.top, frame.width, bottom(plot) - frame.top),
		point: (si, ci) => linePts.get(si)?.[ci] ?? (D.cats[ci].values[si] == null ? null : O.pt(b.centre(ci), s.map(D.cats[ci].values[si]))),
		unitOf: (si) => onSec(si) && s2 ? unit2 : D.unit
	});
	const segs = cols.flatMap((c) => c.segs);
	const onColumn = (box) => segs.find((sg) => contains(segBox(sg), box));
	specs.push(...lineSpecs.map((sp) => ({
		...sp,
		candidates: sp.candidates.flatMap((c) => {
			const sg = onColumn(c.box);
			return sg ? [{
				...c,
				on: segKey(sg),
				color: isDark(fillOf(sg)) ? COLORS.onDark : COLORS.ink
			}] : [c];
		})
	})));
	const extra = layers.layout({
		plot,
		primary: s,
		secondary: s2,
		centre: b.centre,
		anchor(category, series) {
			const ci = cols.findIndex((c) => c.label === category);
			const col = cols[ci];
			if (!col) return;
			if (series === void 0) return col.segs.length ? O.pt(b.centre(ci), s.map(col.hi)) : void 0;
			const si = index(series);
			const seg = col.segs.find((sg) => sg.si === si);
			if (!seg) return trace.anchor(si, ci);
			const [u, v] = segSpan(b, seg);
			return O.pt((u + v) / 2, s.map(seg.value < 0 ? seg.lo : seg.hi));
		}
	}, slots);
	const rows = table.draw(L, slots[guides.indexOf(table.guides[0])]);
	marks.push(...extra.marks, ...rows.marks);
	const snSlot = (hasSec ? secondAxis.guide : end && showAxis ? valueAxis.guide : null) ? slots[guides.indexOf(snGuide)] : void 0;
	specs.push(...extra.labels, ...rows.specs, ...nameSpecs(L, sn, hundred ? hundred.height : 0, snSlot));
	const placement = place(specs, marks, frame, fs);
	const isPill = (p) => arrowed.pills.has(p.spec.id);
	return {
		scene: {
			width: W,
			height: H,
			marks: breakUnder([...withPills(marks, placement.placed.filter(isPill), arrowed.pills), ...labelMarks({
				placed: placement.placed.filter((p) => !isPill(p)),
				dropped: []
			})], placement),
			dropped: [
				...dropped,
				...extra.dropped,
				...placement.dropped
			]
		},
		L,
		linePts
	};
}
// src/core/components/column/index.ts
/** A line or area chart is drawn by the line scene; every other member of the family by the column scene. */
var familyScene = (state, overlays = []) => isLineChart(state) ? lineScene(state, overlays) : columnLayout(state, overlays).scene;
/** Points per value unit on the primary axis; null when the axis is not linear (100%, log or cut) or has no bars. */
function valueScaleOf(state) {
	if (isLineChart(state)) return null;
	const { L } = columnLayout(state);
	if (L.D.is100 || L.s.log || L.s.cut || !L.D.barIdx.length) return null;
	return Math.abs(L.s.map(1) - L.s.map(0));
}
/** Same Scale: every linear chart gets the smallest points-per-unit, so equal values are equally long. */
function sameScale(states) {
	let out = states.map((s) => ({
		...s,
		axisMax: void 0
	}));
	for (let round = 0; round < 32; round++) {
		const scales = out.map(valueScaleOf);
		const k = Math.min(...scales.filter((v) => v !== null));
		if (!Number.isFinite(k)) return out;
		out = out.map((s, i) => {
			if (scales[i] === null) return s;
			const { L } = columnLayout(s);
			const foot = L.s.invertT(L.O.edge(L.plot));
			return {
				...s,
				axisMax: foot + L.O.len(L.plot) / k
			};
		});
	}
	return out;
}
/** Fit Scale to Data: drops the set axis ends (both axes) and tick interval so the scale hugs the data again. */
function fitScaleToData(state) {
	const { axisMin: _min, axisMax: _max, majorUnit: _unit, secondaryAxisMin: _min2, secondaryAxisMax: _max2, ...rest } = state;
	return rest;
}
/** Takes one chart out of a Same Scale group: its own data sets its scale again. */
function resetScale(state) {
	const { axisMax: _max, ...rest } = state;
	return rest;
}
/** Where a universal connector can attach to a column chart, in its own points: each bar's foot and outer segment ends, and line points. */
function columnChartPoints(state) {
	if (isLineChart(state)) return [];
	const { L, linePts } = columnLayout(state);
	const { D, O, s } = L;
	const [a, z] = O.bar ? ["top", "bottom"] : ["left", "right"];
	return D.cols.flatMap((c, ci) => {
		const at = (id, label, p) => ({
			id: `${c.label}|${id}`,
			label: `${c.label} · ${label}`,
			...p
		});
		const pair = (id, label, r, p) => {
			const [u0, u1] = O.bar ? [r.top, bottom(r)] : [r.left, right(r)];
			return [at(`${id}|a`, `${label} ${a}`, O.pt(u0, p)), at(`${id}|b`, `${label} ${z}`, O.pt(u1, p))];
		};
		const name = (si) => D.series[si].name;
		return [
			...c.segs.length ? pair("", "base", L.colBox(ci), s.map(0)) : [],
			...c.segs.filter((sg) => sg.value > 0).flatMap((sg) => pair(name(sg.si), name(sg.si), L.segBox(sg), s.map(sg.hi))),
			...D.lines.flatMap((si) => {
				const p = linePts.get(si)?.[ci];
				return p ? [at(name(si), name(si), p)] : [];
			})
		];
	});
}
/** The values each series gives its native chart, by name. */
function nativeOf(scene) {
	const m = scene.marks.find((k) => k.kind === "native");
	if (m?.kind !== "native") return {};
	const series = m.chart.type === "lines" ? m.chart.series : m.chart.type === "bars" ? [...m.chart.series, ...m.chart.options.lines ?? []] : [];
	return Object.fromEntries(series.map((s) => [s.name, s.values]));
}
function renderStackedColumn(slide, state, offset = {
	left: 0,
	top: 0
}, tagId) {
	const before = slide.shapes.items.length;
	const scene = familyScene(state);
	emit(scene, slide, {
		x: offset.left,
		y: offset.top
	});
	if (!tagId) return;
	const shapes = slide.shapes.items;
	shapes[before]?.tags.add("CHART_STATE", JSON.stringify({
		offset,
		state,
		native: nativeOf(scene)
	}));
	for (let i = before; i < shapes.length; i++) {
		shapes[i].tags.add("CHART_ID", tagId);
		shapes[i].tags.add("CHART_TYPE", "reducto.stackedColumn");
	}
}
var stackedColumnComponent = {
	type: "reducto.stackedColumn",
	fallback: (state) => chartFallback(state, (slide) => {
		const frame = slide.shapes.addGeometricShape("Rectangle", {
			left: 0,
			top: 0,
			width: state.widthPt,
			height: state.heightPt
		});
		frame.fill.clear();
		frame.lineFormat.visible = false;
		renderStackedColumn(slide, state);
	})
};
/** `restart`: a deleted connector; the column starts a new summation from 0. */
var WaterfallColumn = discriminatedUnion("kind", [strictObject({
	label: string().regex(/\S/),
	kind: literal("step"),
	values: array(number()),
	restart: boolean().optional(),
	/** A connector reattached at the column's other end: it runs against its values' sign. */
	reversed: boolean().optional(),
	hundred: number().optional()
}), strictObject({
	label: string().regex(/\S/),
	kind: literal("total"),
	hundred: number().optional()
})]);
var DiffArrow = strictObject({
	from: string(),
	to: string(),
	mode: _enum(["percent", "delta"]),
	/** "level" (default) brackets the two levels; "total" bridges over the columns between them. */
	kind: _enum(["level", "total"]).optional(),
	/** A reattached arrow end: a column's top or bottom instead of the level it ends at. */
	fromEnd: _enum(["top", "bottom"]).optional(),
	toEnd: _enum(["top", "bottom"]).optional()
});
/** A CAGR arrow: the compound growth from one column's value to another's. */
var WaterfallCagr = strictObject({
	from: string(),
	to: string(),
	caption: string().optional(),
	/**
	* The time from `from` to `to` in years, for a rate per year whatever the category labels. By default the rate
	* is per year when both labels are periods (2024, FY24, 2030E, Q1-24, 1Q24, H1 2024, Jan-24, 2024-01; Q3 or Mar
	* without a year count one period per category), and otherwise per category step, captioned "per period", not "p.a.".
	*/
	years: number().positive().optional()
});
var WaterfallState = strictObject({
	orientation: _enum(["column", "bar"]).optional(),
	/** Place the first horizontal bar at the bottom, preserving the running total order. */
	reverseRows: boolean().optional(),
	/** Per-label edits; a column's own value label has no series. */
	labels: array(LabelOverride).optional(),
	/** A value line: a dashed rule across the plot at a value. */
	valueLine: ValueLine.nullable().optional(),
	widthPt: number(),
	heightPt: number(),
	/** Label font size in points (14 by default). */
	fontSize: number().optional(),
	unitPrefix: string().optional(),
	unitSuffix: string().optional(),
	/** Decimals of every label; by default those of the most precise value. */
	decimals: number().optional(),
	series: array(NamedSeries),
	totalColor: string(),
	/**
	* Rise and fall colours, e.g. `{ increase: "#16A34A", decrease: "#DC2626" }`: every floating step piece is filled by
	* the sign of its value, `increase` above zero and `decrease` below, in place of its series colour. A step that
	* stacks several series colours each piece by its own value's sign (a column of +5 and -2 shows one piece of each);
	* a reversed column keeps its values' signs. Columns standing on the baseline (totals, and a first step from zero)
	* keep their own colours. The legend shows Increase and Decrease in place of the series no column shows. Default:
	* none, every piece in its series colour.
	*/
	stepColors: strictObject({
		increase: string(),
		decrease: string()
	}).optional(),
	columns: array(WaterfallColumn),
	arrows: array(DiffArrow),
	cagrArrows: array(WaterfallCagr).optional(),
	/** Value axis break: the range from..to is cut out of every column that spans it. */
	valueBreak: ValueBreak.nullable().optional(),
	/** Category axis breaks: a `//` mark on the baseline just before each named column. */
	categoryBreaks: array(string()).optional(),
	/** Label every floating column's net change above it (an opt-in total label). */
	stepTotals: boolean().optional(),
	/** The category label row: below the columns, or dragged above the plot. */
	categoryAxis: _enum(["bottom", "top"]).optional(),
	/** Series labels: each series' name left of the first column it appears in. */
	seriesLabels: boolean().optional(),
	/** Show the series legend; by default only when there is more than one series. */
	showLegend: boolean().optional(),
	/** The datasheet has a 100%= row under the categories. */
	baseRow: boolean().optional(),
	/** The datasheet runs categories down column A (Transpose Rows and Columns). */
	transposed: boolean().optional(),
	datasheet: Datasheet.optional()
});
var DEFAULT_WATERFALL = {
	widthPt: 864,
	heightPt: 392,
	unitPrefix: "",
	unitSuffix: "",
	series: [{
		name: "Product",
		color: "#64748B"
	}, {
		name: "Services",
		color: "#CBD5E1"
	}],
	totalColor: "#2563EB",
	columns: [
		{
			label: "B2B",
			kind: "step",
			values: [14, 7]
		},
		{
			label: "B2C",
			kind: "step",
			values: [20, 9]
		},
		{
			label: "Revenue",
			kind: "total"
		},
		{
			label: "COGS",
			kind: "step",
			values: [-10, -5]
		},
		{
			label: "Gross margin",
			kind: "total"
		},
		{
			label: "SG&A",
			kind: "step",
			values: [-7, -5]
		},
		{
			label: "EBIT",
			kind: "total"
		}
	],
	arrows: [{
		from: "Revenue",
		to: "Gross margin",
		mode: "percent"
	}]
};
/** Runs the columns into floating pieces; a total's series index is the series count. */
function solve(state) {
	let running = 0;
	return state.columns.map((col) => {
		const restart = col.kind === "step" && !!col.restart;
		if (restart) running = 0;
		const start = col.kind === "total" ? 0 : running;
		const pieces = [];
		if (col.kind === "total") pieces.push({
			lo: Math.min(0, running),
			hi: Math.max(0, running),
			value: running,
			series: state.series.length
		});
		else {
			let up = running;
			let down = running;
			col.values.forEach((value, series) => {
				if (!value) return;
				const v = col.reversed ? -value : value;
				const lo = v > 0 ? up : down + v;
				pieces.push({
					lo,
					hi: lo + Math.abs(v),
					value,
					series
				});
				if (v > 0) up += v;
				else down += v;
				running += v;
			});
		}
		const net = col.kind === "total" ? running : col.values.reduce((a, v) => a + v, 0);
		const lo = Math.min(start, running, ...pieces.map((p) => p.lo));
		const hi = Math.max(start, running, ...pieces.map((p) => p.hi));
		return {
			label: col.label,
			kind: col.kind,
			start,
			end: running,
			net,
			pieces,
			restart,
			lo,
			hi
		};
	});
}
/** A column drawn as one bar from zero: a total, or a lone first value. */
var onBase = (c) => c.kind === "total" || c.start === 0 && c.pieces.length === 1;
/** A floating column of one piece: its value may sit outside it. */
var lone = (c) => !onBase(c) && c.pieces.length === 1;
/** A column labelled at its end with its change: totals, columns from zero, and every step with `stepTotals`. */
var endLabelled = (state, c) => c.kind === "total" || c.start === 0 || !!state.stepTotals;
/** A total is labelled on its top even when it is negative. */
var labelUp = (c) => c.net >= 0 || c.kind === "total";
var totalColor = (state) => state.totalColor || COLORS.fallback;
/** A piece's fill; a floating step piece takes the rise or fall colour of its sign when the chart has `stepColors`. */
var colorOf = (state, p, floating = false) => floating && state.stepColors && p.series < state.series.length ? p.value > 0 ? state.stepColors.increase : state.stepColors.decrease : state.series[p.series]?.color ?? totalColor(state);
var showsLegend = (state) => state.showLegend ?? state.series.length > 1;
/** Legend entries: every series, and the totals only when their colour is not a series colour. */
function legendItems(state, cols) {
	const total = totalColor(state);
	const signed = state.stepColors;
	const shown = signed ? [
		...state.series.filter((_, si) => cols.some((c) => c.kind === "step" && onBase(c) && c.pieces[0]?.series === si)),
		...cols.some((c) => !onBase(c) && c.pieces.some((p) => p.value > 0)) ? [{
			name: "Increase",
			color: signed.increase
		}] : [],
		...cols.some((c) => !onBase(c) && c.pieces.some((p) => p.value < 0)) ? [{
			name: "Decrease",
			color: signed.decrease
		}] : []
	] : state.series;
	const own = shown.some((x) => x.color.toLowerCase() === total.toLowerCase());
	return [...shown, ...own ? [] : [{
		name: "Subtotal / Total",
		color: total
	}]].map((s) => ({
		text: s.name,
		color: s.color,
		swatch: "square"
	}));
}
/**
* Native stacked-column series in axis coordinates: a hidden base, then each series split four ways so Office stacks
* a column's positives up from its start level and its negatives down from it, on either side of zero.
*/
function nativeSeries(state, cols, t) {
	const logical = [...state.series, {
		name: "Total",
		color: totalColor(state)
	}];
	const L = logical.length;
	const signed = state.stepColors;
	const colorIn = (tag, si) => signed && si < state.series.length ? tag.startsWith("+") ? signed.increase : signed.decrease : logical[si].color;
	const group = (tag, reversed) => {
		const own = logical.map((s, si) => ({
			name: `${s.name} ${tag}`,
			color: colorIn(tag, si),
			values: []
		}));
		return reversed ? own.reverse() : own;
	};
	const tags = [
		"- above",
		"+ above",
		"+ below",
		"- below"
	];
	const out = [
		{
			name: "Base +",
			color: null,
			values: [],
			pointColors: []
		},
		{
			name: "Base -",
			color: null,
			values: [],
			pointColors: []
		},
		...tags.flatMap((tag, g) => group(tag, g % 2 === 0))
	];
	const slot = (tag, si) => {
		const g = tags.indexOf(tag);
		return 2 + g * L + (g % 2 === 0 ? L - 1 - si : si);
	};
	for (const col of cols) {
		const row = new Array(out.length).fill(0);
		const base = onBase(col);
		const visible = base ? colorOf(state, col.pieces[0] ?? {
			lo: 0,
			hi: 0,
			value: 0,
			series: L - 1
		}) : null;
		out[0].pointColors.push(visible);
		out[1].pointColors.push(visible);
		if (base) {
			row[0] = Math.max(0, t(col.end));
			row[1] = Math.min(0, t(col.end));
		} else {
			row[0] = Math.max(0, t(col.lo));
			row[1] = Math.min(0, t(col.hi));
			for (const pc of col.pieces) {
				const [lo, hi] = [t(pc.lo), t(pc.hi)];
				row[slot(pc.value > 0 ? "+ above" : "- above", pc.series)] += Math.max(0, hi - Math.max(lo, 0));
				row[slot(pc.value > 0 ? "+ below" : "- below", pc.series)] -= Math.max(0, Math.min(hi, 0) - lo);
			}
		}
		row.forEach((v, i) => out[i].values.push(v));
	}
	return out.filter((s) => s.values.some((v) => v !== 0));
}
var decimalsOf = (state) => state.decimals ?? dataDecimals(state.columns.flatMap((c) => c.kind === "step" ? c.values : []));
var formatter = (state) => (v, o) => fmtVal(v, o?.prefix ?? state.unitPrefix ?? "", o?.suffix ?? state.unitSuffix ?? "", o?.decimals ?? decimalsOf(state));
/** A column's level for an arrow end: the level it ends at, or its top or bottom. */
var levelOf = (c, end) => end === "top" ? Math.max(c.start, c.end) : end === "bottom" ? Math.min(c.start, c.end) : c.end;
/** Difference arrows resolved to columns, their texts measured as pills, and CAGR arrows. */
function arrowsOf(state, cols, fs) {
	const fmt = formatter(state);
	const at = (label) => cols.findIndex((c) => c.label === label);
	const diffs = state.arrows.flatMap((arrow, n) => {
		const [i, j] = [at(arrow.from), at(arrow.to)];
		if (i < 0 || j < 0) return [];
		const [a, b] = [levelOf(cols[i], arrow.fromEnd), levelOf(cols[j], arrow.toEnd)];
		const delta = b - a;
		const of = state.columns[i].hundred ?? Math.abs(a);
		const sign = delta > 0 ? "+" : "";
		const text = arrow.mode === "percent" ? `${sign}${of ? Math.round(delta / of * 100) : 0}%` : sign + fmt(delta);
		const m = measure(text, { size: fs });
		return [{
			n,
			i,
			j,
			a,
			b,
			text,
			m,
			...pillOf(m),
			total: arrow.kind === "total" && i !== j
		}];
	});
	const cagrs = (state.cagrArrows ?? []).flatMap((spec, n) => {
		const [i, j] = [at(spec.from), at(spec.to)];
		if (i < 0 || j < 0 || i === j) return [];
		const [v0, v1] = [cols[i], cols[j]].map((c) => c.kind === "total" ? c.end : c.net);
		const g = cagrOf(v0, v1, spec, Math.abs(j - i));
		if (!g) return [];
		const text = cagrText(g);
		return [makeArrow(`g${n}`, "cagr", endOf(cols, i, 1), endOf(cols, j, 1), 1, text, fs, false, spec.caption)];
	});
	return {
		levels: diffs.filter((d) => !d.total),
		totals: diffs.filter((d) => d.total),
		cagrs
	};
}
/** An arrow end at column i's free end on side `dir`. */
var endOf = (cols, i, dir) => ({
	ci: i,
	u: i,
	value: cols[i].end,
	at: dir > 0 ? cols[i].hi : cols[i].lo
});
/** A difference arrow bridging its columns: under them when none in its span stands above zero, else over them. */
function bridge(cols, d, fs) {
	const [lo, hi] = [Math.min(d.i, d.j), Math.max(d.i, d.j)];
	const dir = cols.slice(lo, hi + 1).every((c) => c.hi <= 1e-9) ? -1 : 1;
	return makeArrow(`a${d.n}`, "diff", endOf(cols, d.i, dir), endOf(cols, d.j, dir), dir, d.text, fs);
}
/**
* The gap each level arrow's shaft stands in (right of column k; the last column's is outside the plot), or null
* when it bridges over instead. Its legs run level from its columns' sides to the shaft, so each must pass clear of
* every column between, `block(m)` being column m's bar and labels on the page (`y` maps a value there); an inner
* gap holds one shaft per stretch, the outside one stacks them, and a shaft passes clear of labels (`shaftMeets`). Right of the right column first, then further right,
* then between the two.
*/
function routes(cols, levels, y, block, shaftMeets = (_k, _y0, _y1) => false, holdsPill = (_k, _a, _y0, _y1) => true) {
	const n = cols.length;
	const used = [];
	const range = (a, b) => Array.from({ length: Math.max(0, b - a + 1) }, (_x, i) => a + i);
	return levels.map((a) => {
		const [ya, yb] = [y(a.a), y(a.b)];
		const [lo, hi] = [Math.min(a.i, a.j), Math.max(a.i, a.j)];
		const clear = (m, at, k) => (k >= m ? range(m + 1, k) : range(k + 1, m - 1)).every((c) => at <= block(c)[0] + 1e-9 || at >= block(c)[1] - 1e-9);
		const free = (k) => k === n - 1 || !used.some((u) => u.k === k && u.lo <= Math.max(ya, yb) && Math.min(ya, yb) <= u.hi) && !shaftMeets(k, Math.min(ya, yb), Math.max(ya, yb)) && holdsPill(k, a, Math.min(ya, yb), Math.max(ya, yb));
		const k = [...range(hi, n - 1), ...range(lo, hi - 1).reverse()].find((k) => free(k) && clear(a.i, ya, k) && clear(a.j, yb, k)) ?? (lo === hi ? hi : null);
		if (k !== null) used.push({
			k,
			lo: Math.min(ya, yb),
			hi: Math.max(ya, yb)
		});
		return k;
	});
}
/** The layout, routing the level arrows again until their routes hold on the page they lay out. */
function layout$1(state, overlays = []) {
	let L = fit(state, null, overlays);
	for (let round = 0; round < 32; round++) {
		const { cols, bands, s, rooms } = L;
		const labels = cols.flatMap((c, m) => {
			const [x, w, top, bot] = [
				bands.centre(m) - rooms[m].wide / 2,
				rooms[m].wide,
				s.map(c.hi),
				s.map(c.lo)
			];
			return [rectAt(x, top - rooms[m].above, w, rooms[m].above), rectAt(x, bot, w, rooms[m].below)];
		});
		const shaftX = (k) => bands.start(k) + bands.width + (bands.step - bands.width) / 2;
		const shaftMeets = (k, y0, y1) => {
			const x = shaftX(k);
			return labels.some((r) => r.height > 0 && segmentMeetsRect([{
				x,
				y: y0
			}, {
				x,
				y: y1
			}], inset(r, 1e-9)));
		};
		const bars = cols.map((c, m) => rectAt(bands.start(m), s.map(c.hi), bands.width, s.map(c.lo) - s.map(c.hi)));
		const holdsPill = (k, a, y0, y1) => {
			const x = shaftX(k);
			const blocked = [...bars, ...labels].filter((r) => r.height > 0 && r.left < x + a.w / 2 && x - a.w / 2 < right(r)).map((r) => [r.top - a.h / 2, bottom(r) + a.h / 2]).sort((p, q) => p[0] - q[0]);
			let at = y0;
			for (const [lo, hi] of blocked) {
				if (lo > at + 1e-9) break;
				at = Math.max(at, hi);
			}
			return at <= y1;
		};
		const next = routes(cols, L.arrows.levels, (v) => s.map(v), (m) => [s.map(cols[m].hi) - rooms[m].above, s.map(cols[m].lo) + rooms[m].below], shaftMeets, holdsPill);
		if (next.every((k, n) => k === L.routed[n])) break;
		L = fit(state, next, overlays);
	}
	return L;
}
/**
* The plot, the column bands and the value scale, shared by the scene and the connector points. Guides dock around
* the plot; the scale is the steepest one that keeps every column, its outside labels and the arrows above it inside.
*/
function fit(state, given, overlays) {
	const fs = fontSizeOf(state);
	const style = { size: fs };
	const pad = em(fs, SPACE.pad);
	const frame = rectAt(0, 0, state.widthPt, state.heightPt);
	const cols = solve(state);
	const fmt = formatter(state);
	const arrows = arrowsOf(state, cols, fs);
	const routed = given ?? routes(cols, arrows.levels, (v) => -v, (m) => [-cols[m].hi, -cols[m].lo]);
	const over = [...arrows.totals, ...arrows.levels.filter((_a, n) => routed[n] === null)].map((d) => bridge(cols, d, fs)).concat(arrows.cagrs);
	const half = (1 - SPACE.bandGap) / 2;
	const bandsFor = (plot) => band(Math.max(1, cols.length), plot.left, right(plot));
	const categories = categoryAxis({
		side: state.categoryAxis === "top" ? "top" : "bottom",
		texts: cols.map((c) => {
			const o = findOverride(state.labels, void 0, c.label, "category");
			return o?.hidden ? null : o?.text ?? c.label;
		}),
		slots: (plot) => cols.map((_c, i) => bandsFor(plot).slot(i)),
		fontSize: fs,
		role: "category"
	});
	const lo = Math.min(0, ...cols.map((c) => c.lo));
	const hi = Math.max(lo + EPS, ...cols.map((c) => c.hi));
	const line = state.valueLine && state.valueLine.value >= lo && state.valueLine.value <= hi ? state.valueLine : null;
	const lineText = line ? measure(line.label ?? fmt(line.value), style) : null;
	const swatch = em(fs, SPACE.swatch);
	const shafts = (plot) => {
		const b = bandsFor(plot);
		let last = -1e400;
		return arrows.levels.map((a, n) => {
			const k = routed[n];
			if (k == null) return NaN;
			if (k < cols.length - 1) return (b.start(k) + b.width + b.start(k + 1)) / 2;
			const x = Math.max(b.start(k) + b.width + pad + a.w / 2, last + pad + a.w / 2);
			last = x + a.w / 2;
			return x;
		});
	};
	const items = showsLegend(state) ? legendItems(state, cols) : [];
	const key = legend(items, fs, state.widthPt * (1 - SPACE.plotShare));
	const seriesW = state.seriesLabels ? Math.max(0, ...state.series.map((s) => lineWidth(s.name, style))) + pad : 0;
	const { plot, slots } = dock(frame, overlayGuides(overlays, [
		categories.guide,
		{
			side: "left",
			size: () => seriesW
		},
		{
			side: "right",
			size: (p) => Math.max(0, ...shafts(p).map((x, n) => routed[n] === cols.length - 1 ? x + arrows.levels[n].w / 2 + pad - right(p) : 0), lineText ? pad + swatch + pad + lineText.width : 0)
		},
		{
			side: "right",
			layer: 1,
			size: () => items.length ? pad + key.width : 0
		}
	]), em(fs, SPACE.gap));
	const bands = bandsFor(plot);
	const endText = (c) => measure(fmt(c.net), style);
	const loneText = (c) => measure(fmt(c.pieces[0].value), style);
	const cut = state.valueBreak;
	const cutOk = !!cut && cut.to > cut.from && cut.from >= 0 && cut.to < hi;
	const domainFor = (len) => cutOk ? {
		...broken(lo, hi, cut, 1, len, em(fs, SPACE.breakGap)),
		min: lo,
		max: hi
	} : {
		min: lo,
		max: hi,
		ticks: [],
		decimals: 0,
		t: (v) => v
	};
	const roomsFor = (outside) => cols.map((c) => {
		let [above, below, wide] = [
			0,
			0,
			0
		];
		if (endLabelled(state, c)) labelUp(c) ? above += endText(c).height + pad : below += endText(c).height + pad, wide = endText(c).width;
		if (outside.has(c)) c.end > c.start ? above += loneText(c).height + pad : below += loneText(c).height + pad, wide = Math.max(wide, loneText(c).width);
		return {
			above,
			below,
			wide
		};
	});
	const topsOf = (rooms) => cols.flatMap((c, i) => [{
		ci: i,
		v: c.hi,
		ext: rooms[i].above,
		dir: 1
	}, {
		ci: i,
		v: c.lo,
		ext: rooms[i].below,
		dir: -1
	}]);
	const reachesFor = (t, rooms) => {
		const up = [{
			a: t(0),
			b: 0
		}];
		const down = [{
			a: -t(0),
			b: 0
		}];
		cols.forEach((c, i) => (up.push({
			a: t(c.hi),
			b: rooms[i].above
		}), down.push({
			a: -t(c.lo),
			b: rooms[i].below
		})));
		for (const r of arrowReaches(over, topsOf(rooms), t, fs, half)) (r.dir > 0 ? up : down).push(r);
		return {
			up,
			down
		};
	};
	let dom = domainFor(plot.height);
	let outside = new Set(cols.filter(lone));
	let fitted = {
		k: 0,
		top: 0
	};
	for (let round = 0, len = plot.height; round < 32; round++) {
		dom = domainFor(len);
		for (let moved = true; moved;) {
			const { up, down } = reachesFor(dom.t, roomsFor(outside));
			const k = fitSpan(down, up, plot.height);
			fitted = {
				k,
				top: reachAt(up, k)
			};
			const inside = [...outside].filter((c) => {
				const m = loneText(c);
				return m.width + 2 * pad <= bands.width && m.height <= fitted.k * (dom.t(c.hi) - dom.t(c.lo));
			});
			inside.forEach((c) => outside.delete(c));
			moved = inside.length > 0;
		}
		const next = fitted.k * (dom.t(hi) - dom.t(lo));
		if (!cutOk || Math.abs(next - len) < .5) break;
		len = next;
	}
	const yAt = (v) => plot.top + fitted.top - fitted.k * dom.t(v);
	const s = scale(dom, yAt(lo), yAt(hi));
	const rooms = roomsFor(outside);
	return {
		fs,
		pad,
		frame,
		plot,
		slots,
		cols,
		bands,
		s,
		fmt,
		arrows,
		routed,
		over,
		half,
		fitTo: {
			t: dom.t,
			k: fitted.k,
			top: fitted.top
		},
		tops: topsOf(rooms),
		shafts: shafts(plot),
		categories: categories.specs(plot),
		key,
		line,
		lineText,
		outside,
		rooms
	};
}
var columnKey = (i) => `c${i}`;
var pieceKey = (i, p) => `c${i}s${p.series}`;
/** A column's box from value `lo` to `hi`. */
var boxOf = (L, i, lo, hi) => rectAt(L.bands.start(i), L.s.map(hi), L.bands.width, L.s.map(lo) - L.s.map(hi));
/** The pieces as drawn: one bar from zero for a column on the base. */
var drawnPieces = (c) => onBase(c) ? [{
	...c.pieces[0],
	lo: Math.min(0, c.end),
	hi: Math.max(0, c.end)
}] : c.pieces;
/** The bars, the axis cut, the baseline, connectors, category breaks and the value line. */
function chartMarks(state, L) {
	const { s, plot, bands, cols, pad, fs } = L;
	const bars = cols.flatMap((c, i) => drawnPieces(c).map((p) => ({
		kind: "rect",
		role: "bar",
		key: pieceKey(i, p),
		rect: boxOf(L, i, p.lo, p.hi),
		fill: colorOf(state, p, !onBase(c))
	})));
	const marks = [{
		kind: "native",
		role: "bars",
		plot,
		chart: {
			type: "bars",
			categories: cols.map((c) => c.label),
			series: nativeSeries(state, cols, s.t),
			options: {
				type: "ColumnStacked",
				min: s.invertT(bottom(plot)),
				max: s.invertT(plot.top),
				gapWidth: SPACE.bandGap / (1 - SPACE.bandGap) * 100
			}
		},
		drawn: bars
	}];
	marks.push(...cutMarks(s, cols.map((c, i) => ({
		u0: bands.start(i),
		u1: bands.start(i) + bands.width,
		lo: c.lo,
		hi: c.hi
	})), fs, (x, y) => ({
		x,
		y
	})));
	const y0 = s.map(0);
	marks.push(line$1({
		x: plot.left,
		y: y0
	}, {
		x: right(plot),
		y: y0
	}, "baseline"));
	const connector = {
		color: COLORS.ink,
		weight: STROKE.grid,
		dash: "dash"
	};
	cols.forEach((c, i) => {
		if (i === 0 || c.restart) return;
		const y = s.map(cols[i - 1].end);
		marks.push(line$1({
			x: bands.start(i - 1) + bands.width,
			y
		}, {
			x: bands.start(i),
			y
		}, "connector", connector));
	});
	const breaks = (state.categoryBreaks ?? []).map((l) => cols.findIndex((c) => c.label === l)).filter((i) => i > 0);
	marks.push(...categoryBreakMarks(breaks.map((i) => bands.start(i) - (bands.step - bands.width) / 2), y0, fs, (x, y) => ({
		x,
		y
	}), false));
	if (L.line) {
		const y = s.map(L.line.value);
		const color = L.line.color ?? COLORS.ink;
		const sw = em(fs, SPACE.swatch);
		marks.push({
			...line$1({
				x: plot.left,
				y
			}, {
				x: right(plot),
				y
			}, "value-line", {
				color,
				weight: STROKE.axis,
				dash: "dash"
			}, "vl"),
			breaks: true
		}, {
			kind: "rect",
			role: "value-pointer",
			key: "vl",
			rect: rectAt(right(plot) + pad, y - sw / 2, sw, sw),
			fill: color,
			preset: "LeftArrow",
			adjustments: [1, 1]
		});
	}
	return marks;
}
/** Difference and CAGR arrows, and a pill label for each that slides along its own arrow. */
function arrowMarks(L) {
	const { s, bands, fs, arrows, routed, plot, fitTo } = L;
	const marks = [];
	const specs = [];
	const pills = /* @__PURE__ */ new Map();
	const leg = {
		color: COLORS.ink,
		weight: STROKE.leader,
		dash: "dash"
	};
	arrows.levels.forEach((a, n) => {
		const k = routed[n];
		if (k == null) return;
		const x = L.shafts[n];
		const key = `a${a.n}`;
		const [ya, yb] = [s.map(a.a), s.map(a.b)];
		for (const [i, y] of [[a.i, ya], [a.j, yb]]) marks.push(line$1({
			x: k >= i ? bands.start(i) + bands.width : bands.start(i),
			y
		}, {
			x,
			y
		}, "arrow-leg", leg, key));
		marks.push(arrowMark({
			x,
			y: ya
		}, {
			x,
			y: yb
		}, key));
		pills.set(key, a);
		specs.push(pillSpec(key, a, {
			x,
			y: ya
		}, {
			x,
			y: yb
		}, fs));
	});
	const at = (e, o) => ({
		x: bands.centre(0) + e.u * bands.step,
		y: plot.top + fitTo.top - o
	});
	const over = arrowMarks$1(L.over, L.tops, fitTo.t, fitTo.k, 0, at, fs, L.half);
	over.pills.forEach((p, key) => pills.set(key, p));
	return {
		marks: [...marks, ...over.marks],
		specs: [...specs, ...over.specs],
		pills
	};
}
/** Every value, category, series and value-line label: one spec each, in preference order of spots. */
function labelSpecs(state, L) {
	const { s, cols, fs, pad, frame } = L;
	const style = { size: fs };
	const oneLine = (text) => labelShapes(text, style).filter((m) => m.lines.length === 1);
	const specs = [];
	const cut = s.cut && {
		top: s.mapT(s.t(s.cut.from) + s.cut.gap),
		bottom: s.mapT(s.t(s.cut.from))
	};
	cols.forEach((c, i) => {
		const box = boxOf(L, i, c.lo, c.hi);
		if (!onBase(c)) for (const p of c.pieces) {
			const series = state.series[p.series]?.name;
			const o = findOverride(state.labels, series, c.label);
			const text = o?.text ?? L.fmt(lone(c) ? p.value : Math.abs(p.value), o);
			const r = boxOf(L, i, p.lo, p.hi);
			const fill = colorOf(state, p, true);
			const key = pieceKey(i, p);
			if (o?.placement && !o.hidden) {
				const at = beside(box, measure(text, style), o.placement, fs);
				const from = o.placement === "above" ? {
					x: centre(box).x,
					y: bottom(at.box)
				} : {
					x: centre(box).x,
					y: at.box.top
				};
				const into = o.placement === "above" ? box.top + pad : bottom(box) - pad;
				specs.push({
					id: key,
					text,
					key,
					color: COLORS.ink,
					candidates: [at],
					fixed: {
						...at,
						leader: [from, {
							x: from.x,
							y: into
						}]
					}
				});
				continue;
			}
			const parts = cut && r.top < cut.top && bottom(r) > cut.bottom ? [
				rectAt(r.left, r.top, r.width, cut.top - r.top),
				rectAt(r.left, cut.bottom, r.width, bottom(r) - cut.bottom),
				r
			] : [r];
			const shapes = oneLine(text);
			const inside = parts.flatMap((part, k) => shapes.filter((m) => m.width + 2 * pad <= part.width && m.height <= part.height).map((m) => ({
				...centred(centre(part), m, em(fs, LABEL_COST.rank * k + LABEL_COST.shape * m.rank)),
				color: isDark(fill) ? COLORS.onDark : COLORS.ink
			})));
			const outside = lone(c) ? shapes.map((m) => beside(r, m, c.end > c.start ? "above" : "below", fs, em(fs, LABEL_COST.leader + LABEL_COST.shape * m.rank))) : [];
			const home = centred(centre(r), measure(text, style)).box;
			specs.push(...withOverride({
				id: key,
				text,
				key,
				color: COLORS.ink,
				candidates: [...inside, ...outside],
				home
			}, o));
		}
		if (endLabelled(state, c)) {
			const o = findOverride(state.labels, void 0, c.label);
			const text = o?.text ?? L.fmt(c.net, o);
			const up = labelUp(c);
			const candidates = around({
				x: centre(box).x,
				y: up ? box.top : bottom(box),
				r: 0
			}, oneLine(text), frame, fs, [{
				x: 0,
				y: up ? -1 : 1
			}]);
			specs.push(...withOverride({
				id: columnKey(i),
				text,
				key: columnKey(i),
				color: COLORS.ink,
				candidates
			}, o));
		}
	});
	specs.push(...L.categories);
	if (state.seriesLabels) state.series.forEach((x, si) => {
		const i = cols.findIndex((c) => c.pieces.some((p) => p.series === si));
		const p = i < 0 ? void 0 : drawnPieces(cols[i]).find((q) => q.series === si);
		if (!p) return;
		const r = boxOf(L, i, p.lo, p.hi);
		const candidates = oneLine(x.name).map((m) => beside(r, m, "left", fs, em(fs, LABEL_COST.shape * m.rank)));
		specs.push({
			id: `series${si}`,
			text: x.name,
			key: pieceKey(i, p),
			color: COLORS.ink,
			candidates
		});
	});
	if (L.line && L.lineText) {
		const y = s.map(L.line.value);
		const m = L.lineText;
		const at = {
			box: rectAt(right(L.plot) + pad + em(fs, SPACE.swatch) + pad, y - m.height / 2, m.width, m.height),
			text: m,
			align: "left",
			cost: 0
		};
		specs.push({
			id: "vl",
			text: m.lines.join(" "),
			key: "vl",
			color: L.line.color ?? COLORS.ink,
			candidates: [at]
		});
	}
	return specs;
}
/** Both horizontal directions share the vertical waterfall's running totals and native series. */
function horizontalLayout(state, overlays = []) {
	const cols = solve(state), fs = fontSizeOf(state), pad = em(fs, SPACE.pad), fmt = formatter(state);
	const frame = rectAt(0, 0, state.widthPt, state.heightPt);
	const names = Math.min(frame.width * (1 - SPACE.plotShare), Math.max(...cols.map((c) => measure(c.label, { size: fs }).width)) + 2 * pad);
	const values = Math.max(...cols.map((c) => measure(fmt(c.net), { size: fs }).width)) + 2 * pad;
	const diff = arrowsOf(state, cols, fs);
	const arrows = [...diff.levels, ...diff.totals];
	const tracks = arrows.map((a) => a.m.width + 2 * pad);
	const key = legend(showsLegend(state) ? legendItems(state, cols) : [], fs, frame.width, true);
	const { plot, slots } = dock(frame, overlayGuides(overlays, [
		{
			side: "left",
			size: () => names
		},
		{
			side: "right",
			size: () => values + tracks.reduce((a, b) => a + b, 0)
		},
		{
			side: "top",
			size: () => state.valueLine ? fs * 2 : 0
		},
		{
			side: "bottom",
			size: () => key.height
		}
	]), pad);
	const lo = Math.min(0, ...cols.map((c) => c.lo)), hi = Math.max(0, ...cols.map((c) => c.hi));
	const max = hi === lo ? 1 : hi;
	const x = scale(linear(lo, max, 2, {
		min: lo,
		max
	}), plot.left, right(plot)).map;
	const bands = band(cols.length, plot.top, bottom(plot));
	const row = (i) => state.reverseRows ? cols.length - 1 - i : i;
	const y = (i) => bands.centre(row(i));
	const box = (i, a, b) => rectAt(x(a), bands.start(row(i)), x(b) - x(a), bands.width);
	return {
		cols,
		fs,
		pad,
		fmt,
		frame,
		plot,
		slots,
		lo,
		hi: max,
		x,
		bands,
		y,
		box,
		arrows,
		values,
		tracks,
		key
	};
}
function horizontalScene(state, overlays) {
	const { cols, fs, pad, fmt, frame, plot, slots, lo, hi, x, bands, y, box, arrows, values, tracks, key } = horizontalLayout(state, overlays);
	const drawn = [], specs = [];
	const marks = [{
		kind: "native",
		role: "bars",
		plot,
		drawn,
		chart: {
			type: "bars",
			categories: cols.map((c) => c.label),
			series: nativeSeries(state, cols, (v) => v),
			options: {
				type: "BarStacked",
				reverseCategories: !state.reverseRows,
				min: lo,
				max: hi,
				gapWidth: SPACE.bandGap / (1 - SPACE.bandGap) * 100
			}
		}
	}];
	const connector = {
		color: COLORS.ink,
		weight: STROKE.grid,
		dash: "dash"
	};
	marks.push(line$1({
		x: x(0),
		y: plot.top
	}, {
		x: x(0),
		y: bottom(plot)
	}, "baseline"));
	const add = (id, text, candidates, role, color = COLORS.ink) => specs.push({
		id,
		key: id,
		text,
		role,
		color,
		candidates
	});
	cols.forEach((c, i) => {
		const name = labelShapes(c.label, { size: fs }).map((m) => beside(box(i, lo, lo), m, "left", fs));
		add("cat" + i, c.label, name, "category");
		if (i && !c.restart) {
			const u = x(cols[i - 1].end), d = state.reverseRows ? -1 : 1;
			marks.push(line$1({
				x: u,
				y: y(i - 1) + d * bands.width / 2
			}, {
				x: u,
				y: y(i) - d * bands.width / 2
			}, "connector", connector));
		}
		for (const p of drawnPieces(c)) {
			if (p.hi === p.lo) continue;
			const r = box(i, p.lo, p.hi), fill = colorOf(state, p, !onBase(c)), id = pieceKey(i, p);
			drawn.push({
				kind: "rect",
				role: "bar",
				rect: r,
				fill,
				key: id
			});
			if (!onBase(c)) {
				const text = fmt(p.value), m = measure(text, { size: fs });
				const inside = m.width + 2 * pad <= r.width && m.height <= r.height ? [{
					...centred(centre(r), m),
					color: isDark(fill) ? COLORS.onDark : COLORS.ink
				}] : [];
				add(id, text, [
					...inside,
					beside(r, m, "right", fs, pad),
					beside(r, m, "left", fs, 2 * pad)
				], "value");
			}
		}
		if (endLabelled(state, c) || !c.pieces.length) {
			const text = fmt(c.net), m = measure(text, { size: fs }), r = box(i, c.lo, c.hi);
			add(columnKey(i), text, [beside(r, m, "right", fs), beside(r, m, "left", fs, pad)], "total");
		}
	});
	const rule = state.valueLine;
	if (rule && rule.value >= lo && rule.value <= hi) {
		const at = x(rule.value), color = rule.color ?? COLORS.ink;
		marks.push({
			...line$1({
				x: at,
				y: plot.top
			}, {
				x: at,
				y: bottom(plot)
			}, "value-line", {
				...connector,
				color,
				weight: STROKE.axis
			}),
			breaks: true
		});
		if (rule.label) add("vl", rule.label, [centred({
			x: at,
			y: plot.top - fs
		}, measure(rule.label, { size: fs }))], "value-line-label", color);
	}
	let cursor = right(plot) + values;
	arrows.forEach((a, i) => {
		const u = cursor + tracks[i] / 2;
		cursor += tracks[i];
		const from = {
			x: u,
			y: y(a.i)
		}, to = {
			x: u,
			y: y(a.j)
		};
		marks.push({
			...line$1({
				x: x(a.a),
				y: from.y
			}, from, "extension", connector),
			breaks: true
		}, {
			...line$1({
				x: x(a.b),
				y: to.y
			}, to, "extension", connector),
			breaks: true
		}, {
			...line$1(from, to, "arrow", {
				color: COLORS.ink,
				weight: STROKE.axis,
				arrow: true
			}),
			breaks: true
		});
		add("delta" + i, a.text, [centred({
			x: u,
			y: (from.y + to.y) / 2
		}, a.m)], "difference");
	});
	if (key.height) marks.push(...key.marks({
		x: frame.left + pad,
		y: slots.at(-1).top
	}));
	applyOverlays(overlays, slots, {
		plot,
		frame,
		fontSize: fs,
		anchor(category, series) {
			const i = cols.findIndex((c) => c.label === category);
			if (i >= 0 && series === void 0) return {
				x: x(cols[i].end),
				y: y(i)
			};
		}
	}, marks, specs);
	const placed = place(specs, marks, frame, fs);
	marks.push(...labelMarks(placed));
	return {
		width: frame.width,
		height: frame.height,
		marks: breakUnder(marks, placed),
		dropped: placed.dropped
	};
}
/** A stacked waterfall as a scene: native stacked columns with a hidden base, connectors, arrows, placed labels. */
function waterfallScene(state, overlays = []) {
	if (state.orientation === "bar") return horizontalScene(state, overlays);
	const L = layout$1(state, overlays);
	const marks = chartMarks(state, L);
	const arrows = arrowMarks(L);
	marks.push(...arrows.marks);
	const dropped = [];
	if (L.key.height) {
		const legendSlot = L.slots.at(-1);
		const entries = fitEntries(L.key.marks({
			x: legendSlot.left + L.pad,
			y: L.plot.top
		}), L.frame, "no room in the legend");
		marks.push(...entries.marks);
		dropped.push(...entries.dropped);
	}
	const specs = [...labelSpecs(state, L), ...arrows.specs];
	applyOverlays(overlays, L.slots, {
		plot: L.plot,
		frame: L.frame,
		fontSize: L.fs,
		anchor(category, series) {
			const i = L.cols.findIndex((c) => c.label === category);
			const c = L.cols[i];
			if (!c || series !== void 0) return;
			return {
				x: L.bands.centre(i),
				y: L.s.map(c.end)
			};
		}
	}, marks, specs);
	const placement = place(specs, marks, L.frame, L.fs);
	const isPill = (p) => arrows.pills.has(p.spec.id);
	const all = [...withPills(marks, placement.placed.filter(isPill), arrows.pills), ...labelMarks({
		placed: placement.placed.filter((p) => !isPill(p)),
		dropped: []
	})];
	return {
		width: state.widthPt,
		height: state.heightPt,
		marks: breakUnder(all, placement),
		dropped: [...dropped, ...placement.dropped]
	};
}
function renderWaterfall(slide, state) {
	emit(waterfallScene(state), slide);
}
/** Where a universal connector can attach: the top and bottom corners of each column. */
function waterfallPoints(state) {
	if (state.orientation === "bar") {
		const { cols, box } = horizontalLayout(state);
		return cols.flatMap((c, i) => {
			const r = box(i, c.lo, c.hi);
			return ["top", "bottom"].flatMap((edge, k) => ["a", "b"].map((end, j) => ({
				id: c.label + "|" + edge + "|" + end,
				label: c.label + " · " + (k ? "left" : "right") + " " + (j ? "bottom" : "top"),
				x: k ? r.left : right(r),
				y: j ? bottom(r) : r.top
			})));
		});
	}
	const L = layout$1(state);
	return L.cols.flatMap((c, i) => {
		const box = boxOf(L, i, c.lo, c.hi);
		const pair = (id, y) => [{
			id: `${c.label}|${id}|a`,
			label: `${c.label} · ${id} left`,
			x: box.left,
			y
		}, {
			id: `${c.label}|${id}|b`,
			label: `${c.label} · ${id} right`,
			x: right(box),
			y
		}];
		return [...pair("top", box.top), ...pair("bottom", bottom(box))];
	});
}
var waterfallComponent = {
	type: "reducto.waterfall",
	fallback: (state) => chartFallback(state, (slide) => renderWaterfall(slide, state))
};
// src/core/components/symbol.ts
var SymbolKind = _enum(["harvey", "check"]);
/** A checkbox: a tick, a cross, or an empty box. */
var CheckMark = _enum([
	"check",
	"cross",
	"empty"
]);
/** A standalone Harvey ball or checkbox element. */
var SymbolState = strictObject({
	widthPt: number(),
	heightPt: number(),
	kind: SymbolKind,
	/** The Harvey ball's filled share, 0 to 1, in quarter steps. */
	fill: number().min(0).max(1),
	mark: CheckMark,
	/** The Harvey ball's fill and outline. */
	color: string(),
	/** The symbol's diameter, set by the font size; the frame never scales it. */
	sizePt: number().optional()
});
/** A standalone symbol's default diameter: one symbol (SPACE.symbol em) of the default text. */
var DEFAULT_SYMBOL = SPACE.symbol * 14;
var SYMBOL_SIZE = {
	harvey: DEFAULT_SYMBOL,
	check: DEFAULT_SYMBOL
};
/** Harvey ball glyphs from empty to full, a quarter apart. */
var HARVEY_GLYPHS = [
	"○",
	"◔",
	"◑",
	"◕",
	"●"
];
var QUARTERS = HARVEY_GLYPHS.length - 1;
var DEFAULT_HARVEY_BALL = {
	widthPt: 18,
	heightPt: 18,
	kind: "harvey",
	fill: .5,
	mark: "check",
	color: "#000000"
};
({ ...DEFAULT_HARVEY_BALL });
/**
* A Harvey ball of diameter `d` centred on `c`: an outlined circle, solid when full, under a wedge from 12 o'clock
* for a partial fill.
*/
function harveyMarks(c, d, fraction, color, key) {
	const f = Math.max(0, Math.min(1, Number.isFinite(fraction) ? fraction : 0));
	const stroke = {
		color,
		weight: STROKE.axis
	};
	const full = f >= 1;
	const marks = [{
		kind: "disc",
		role: "harvey",
		key,
		disc: {
			...c,
			r: d / 2
		},
		fill: full ? color : "",
		stroke
	}];
	if (f > 0 && !full) marks.push({
		kind: "rect",
		role: "harvey",
		key,
		rect: rectAt(c.x - d / 2, c.y - d / 2, d, d),
		preset: "Pie",
		adjustments: [270, (270 + f * 360) % 360],
		fill: color,
		stroke
	});
	return marks;
}
/** A checkbox of side `d` centred on `c`: a tick (true), a cross (false) or empty (null). */
function checkMarks(c, d, on, color, key) {
	const stroke = {
		color,
		weight: STROKE.axis
	};
	const at = (p) => ({
		x: c.x - d / 2 + p.x * d,
		y: c.y - d / 2 + p.y * d
	});
	const box = {
		kind: "rect",
		role: "checkbox",
		key,
		rect: rectAt(c.x - d / 2, c.y - d / 2, d, d),
		stroke
	};
	if (on === null) return [box];
	return [box, ...(on ? [GLYPH.tick] : GLYPH.cross).map((g) => ({
		kind: "path",
		role: "checkbox",
		key,
		points: g.map(at),
		stroke: {
			color,
			weight: STROKE.trend
		}
	}))];
}
/** A bare check mark in a square of side `d` centred on `c`, with no box. */
function tickMarks(c, d, color, key) {
	return [{
		kind: "path",
		role: "tick",
		key,
		points: GLYPH.tick.map((p) => ({
			x: c.x - d / 2 + p.x * d,
			y: c.y - d / 2 + p.y * d
		})),
		stroke: {
			color,
			weight: STROKE.heavy
		}
	}];
}
/** A rating's block arrow, turned to its direction and sized so it stays inside a square of side `d` centred on `c`. */
function ratingMarks(c, d, rating, key) {
	const { color, angle } = RATING[rating];
	const [cos, sin] = [Math.cos(radians(angle)), Math.sin(radians(angle))];
	const turned = GLYPH.arrow.map((p) => ({
		x: (p.x - .5) * cos - (p.y - .5) * sin,
		y: (p.x - .5) * sin + (p.y - .5) * cos
	}));
	const span = Math.max(...turned.map((p) => Math.abs(p.x)), ...turned.map((p) => Math.abs(p.y)));
	const k = d / 2 / span;
	return [{
		kind: "path",
		role: "rating",
		key,
		points: turned.map((p) => ({
			x: c.x + p.x * k,
			y: c.y + p.y * k
		})),
		fill: color
	}];
}
var ON = {
	check: true,
	cross: false,
	empty: null
};
function symbolScene(state) {
	const c = {
		x: state.widthPt / 2,
		y: state.heightPt / 2
	};
	const d = state.sizePt ?? SYMBOL_SIZE[state.kind];
	const marks = state.kind === "check" ? checkMarks(c, d, ON[state.mark] ?? null, state.color) : harveyMarks(c, d, state.fill, state.color);
	return {
		width: state.widthPt,
		height: state.heightPt,
		marks: [frameMark(state.widthPt, state.heightPt), ...marks],
		dropped: []
	};
}
/** A symbol's connect points: the box of the drawn symbol, which sits centred in its frame at its own size. */
function symbolPoints(state) {
	const d = state.sizePt ?? SYMBOL_SIZE[state.kind];
	const x0 = (state.widthPt - d) / 2;
	const y0 = (state.heightPt - d) / 2;
	return boxPoints(d, d).map((p) => ({
		...p,
		x: x0 + p.x,
		y: y0 + p.y
	}));
}
var symbolComponent = {
	type: "reducto.symbol",
	fallback: (state) => chartFallback(state, (slide) => emit(symbolScene(state), slide))
};
var MARKS = [
	"check",
	"cross",
	"empty"
];
/** Double-click on a symbol: a Harvey ball fills a quarter more and wraps; a checkbox steps its mark. */
function cycleSymbol(state, step = 1) {
	if (state.kind === "harvey") {
		const n = HARVEY_GLYPHS.length;
		const q = ((Math.round(state.fill * QUARTERS) + step) % n + n) % n;
		return {
			...state,
			fill: q / QUARTERS
		};
	}
	const i = MARKS.indexOf(state.mark);
	return {
		...state,
		mark: MARKS[((i + step) % MARKS.length + MARKS.length) % MARKS.length]
	};
}
// src/core/components/connector.ts
var DEFAULT_CONNECTOR = {
	widthPt: 100 + 2 * SPACE.connectorEnd,
	heightPt: 2 * SPACE.connectorEnd,
	from: {
		element: "",
		point: "box:r"
	},
	to: {
		element: "",
		point: "box:l"
	},
	route: "straight",
	arrows: "none",
	dash: "lgDash",
	color: "#000000",
	weight: .25,
	a: {
		x: SPACE.connectorEnd,
		y: SPACE.connectorEnd
	},
	b: {
		x: 100 + SPACE.connectorEnd,
		y: SPACE.connectorEnd
	}
};
/** Every point a connector can attach to on an element of `type`, in the element's own points. */
var OWN_POINTS = {
	"reducto.stackedColumn": columnChartPoints,
	"reducto.pie": piePoints,
	"reducto.mekko": mekkoPoints,
	"reducto.waterfall": waterfallPoints,
	"reducto.gantt": ganttPoints,
	"reducto.symbol": symbolPoints
};
function connectPoints(type, state) {
	const size = state;
	const own = OWN_POINTS[type]?.(state) ?? [];
	const ids = new Set(own.map((p) => p.id));
	return [...own, ...boxPoints(size.widthPt ?? 0, size.heightPt ?? 0).filter((p) => !ids.has(p.id))];
}
/** The connector's slide box and its ends inside it, for ends at slide points `p` and `q`. */
function connectorBox(p, q) {
	const left = Math.min(p.x, q.x) - SPACE.connectorEnd;
	const top = Math.min(p.y, q.y) - SPACE.connectorEnd;
	return {
		left,
		top,
		widthPt: Math.abs(q.x - p.x) + 2 * SPACE.connectorEnd,
		heightPt: Math.abs(q.y - p.y) + 2 * SPACE.connectorEnd,
		a: {
			x: p.x - left,
			y: p.y - top
		},
		b: {
			x: q.x - left,
			y: q.y - top
		}
	};
}
/** The path's corners, start to end. */
function connectorPath(s) {
	const { a, b } = s;
	if (s.route === "horizontal") return [
		a,
		{
			x: b.x,
			y: a.y
		},
		b
	];
	if (s.route === "vertical") return [
		a,
		{
			x: a.x,
			y: b.y
		},
		b
	];
	return [a, b];
}
var connectorComponent = {
	type: "reducto.connector",
	fallback: (state) => chartFallback(state, (slide) => {
		const frame = slide.shapes.addGeometricShape("Rectangle", {
			left: 0,
			top: 0,
			width: state.widthPt,
			height: state.heightPt
		});
		frame.fill.clear();
		frame.lineFormat.visible = false;
		const [start, ...rest] = connectorPath(state);
		const fb = slide.shapes.buildFreeform("Corner", start.x, start.y);
		for (const p of rest) fb.addNodes("Line", "Corner", p.x, p.y);
		const line = fb.convertToShape();
		line.fill.clear();
		const lf = line.lineFormat;
		lf.color = state.color;
		lf.weight = state.weight;
		if (state.dash !== "solid") lf.presetDash = state.dash;
		if (state.arrows !== "none") lf.endArrowheadStyle = "Triangle";
		if (state.arrows === "both") lf.beginArrowheadStyle = "Triangle";
	})
};
// src/core/components/chain.ts
/** A bar over a run of columns, such as a phase or a workstream; `from` and `to` name its end columns. */
var SpanGroup = strictObject({
	label: string(),
	from: string(),
	to: string(),
	color: string().optional()
});
/** Each group's lane over `names`: wider groups sit higher, and a group takes the first lane where it overlaps none. */
function lanesOf(names, groups) {
	const index = new Map(names.map((s, i) => [s, i]));
	const spans = groups.flatMap((group) => {
		const i = index.get(group.from);
		const j = index.get(group.to);
		return i === void 0 || j === void 0 ? [] : [{
			group,
			a: Math.min(i, j),
			b: Math.max(i, j),
			lane: 0
		}];
	});
	spans.sort((x, y) => y.b - y.a - (x.b - x.a));
	const lanes = [];
	for (const span of spans) {
		let lane = lanes.findIndex((taken) => taken.every(([x, y]) => span.b < x || span.a > y));
		if (lane < 0) lane = lanes.push([]) - 1;
		lanes[lane].push([span.a, span.b]);
		span.lane = lane;
	}
	return spans;
}
var laneCount = (lanes) => lanes.reduce((m, l) => Math.max(m, l.lane + 1), 0);
/** A rounded rect whose corners have a radius of `r`. */
var rounded = (rect, r) => ({
	preset: "RoundRectangle",
	adjustments: [r / Math.max(EPS, Math.min(rect.width, rect.height))]
});
/** Text white on a dark fill, ink on a light one. */
var textOn = (fill) => isDark(fill) ? COLORS.onDark : COLORS.ink;
var spanW = (c, a, b) => c.xs[b] + c.cols[b] - c.xs[a];
var inkBox = (box, pad) => rectAt(box.left + pad, box.top + pad, Math.max(0, box.width - 2 * pad), Math.max(0, box.height - 2 * pad));
/**
* A box filled with `fill` and its label centred in it in bold, white on a dark fill, a pad inside: a table's bar
* header or block row header, a logo wall's group label.
*/
function filledLabel(rect, label, style, fill, pad, role, key) {
	return {
		mark: {
			kind: "rect",
			role,
			key,
			rect,
			fill
		},
		text: {
			text: label,
			style: {
				...style,
				bold: true,
				align: "center",
				color: textOn(fill)
			},
			box: inkBox(rect, pad),
			ax: .5,
			ay: .5,
			role,
			key
		}
	};
}
/** Group bars, one lane `laneH` tall per row from `top`, `gap` apart, filled with the group's colour or `fill`. */
function groupMarks(lanes, c, top, laneH, gap, fill) {
	const marks = [];
	const texts = [];
	for (const { group, a, b, lane } of lanes) {
		const key = `group:${lane}:${a}`;
		const rect = rectAt(c.xs[a], top + lane * (laneH + gap), spanW(c, a, b), laneH);
		const color = group.color ?? fill;
		marks.push({
			kind: "rect",
			role: "group",
			key,
			rect,
			fill: color,
			...rounded(rect, c.pad)
		});
		if (group.label.trim()) texts.push({
			text: group.label,
			style: {
				size: c.fs,
				bold: true,
				color: textOn(color)
			},
			box: inkBox(rect, c.pad),
			ax: .5,
			ay: .5,
			role: "group",
			key
		});
	}
	return {
		marks,
		texts
	};
}
/** How far a chain step's point reaches at height `h`. */
var chainDepth = (h) => OFFICE.chevronPoint * h;
/** Where a step's label starts inside it: clear of the notch (a pad on the first step) and of the number badge. */
var chainInset = (i, depth, pad, badge) => Math.max(i === 0 ? pad : depth, badge);
/** The height a chain of these labels needs, its labels wrapped in their columns, at least one line and a pad either side. */
function chainHeight(labels, c, depth, badge) {
	const bold = {
		size: c.fs,
		bold: true
	};
	const one = lineHeight(c.fs) + 2 * c.pad;
	return Math.max(one, ...labels.map((l, i) => l.trim() ? measure(l, bold, c.cols[i] - chainInset(i, depth, c.pad, badge)).height + 2 * c.pad : 0));
}
/**
* A pentagon then chevrons, each over its column and reaching `depth` into the gap after it, `h` tall from `top`;
* `badge` > 0 numbers them in discs on their top-left corners.
*/
function chainMarks(steps, c, top, h, depth, badge) {
	const marks = [];
	const texts = [];
	const { fs, pad } = c;
	steps.forEach((step, i) => {
		const key = `step:${i}`;
		const rect = rectAt(c.xs[i], top, c.cols[i] + depth, h);
		marks.push({
			kind: "rect",
			role: "step",
			key,
			rect,
			preset: i === 0 ? "HomePlate" : "Chevron",
			adjustments: [depth / Math.min(rect.width, rect.height)],
			fill: step.fill,
			stroke: step.outline ? {
				color: COLORS.ink,
				weight: STROKE.axis
			} : void 0
		});
		const left = rect.left + chainInset(i, depth, pad, badge);
		const label = rectAt(left, rect.top + pad, rect.left + c.cols[i] - left, h - 2 * pad);
		if (step.label.trim()) texts.push({
			text: step.label,
			style: {
				size: fs,
				bold: true,
				color: textOn(step.fill)
			},
			box: label,
			ax: .5,
			ay: .5,
			role: "step",
			key
		});
		if (badge > 0) {
			const disc = {
				x: rect.left + badge / 2,
				y: top,
				r: badge / 2
			};
			marks.push({
				kind: "disc",
				role: "badge",
				key,
				disc,
				fill: COLORS.onDark,
				stroke: {
					color: COLORS.ink,
					weight: STROKE.axis
				}
			});
			const side = badge / Math.SQRT2;
			texts.push({
				text: String(i + 1),
				style: {
					size: fs,
					bold: true,
					color: COLORS.ink
				},
				box: rectAt(disc.x - side / 2, disc.y - side / 2, side, side),
				ax: .5,
				ay: .5,
				role: "badge",
				key
			});
		}
	});
	return {
		marks,
		texts
	};
}
// src/core/components/logo-wall.ts
/** A group of players on the wall: its label and its logos, by company name. */
var LogoGroup = strictObject({
	label: string(),
	logos: array(string())
});
var LogoWallState = strictObject({
	widthPt: number(),
	heightPt: number(),
	/** One group with an empty label is a plain wall. */
	groups: array(LogoGroup),
	/** Groups side by side under header bars, or stacked with their labels in blocks at the left. */
	layout: _enum(["columns", "rows"]),
	/** Logos per row in every group; by default each group takes the count that gives the largest placeholders. */
	perRow: number().optional(),
	/** Logos drawn with an accent border and bold names. */
	highlight: array(string()),
	/** The highlight border. */
	accentColor: string(),
	/** Label font size in points (14 by default); names take at most this size. */
	fontSize: number().optional(),
	datasheet: Datasheet.optional()
});
var DEFAULT_LOGO_WALL = {
	widthPt: 864,
	heightPt: 392,
	layout: "columns",
	accentColor: "#A61C1C",
	highlight: ["Kestrel Group"],
	groups: [
		{
			label: "Platforms",
			logos: [
				"Corvane Systems",
				"Bluefen",
				"Altamira Cloud",
				"Quillbridge",
				"Novaterra",
				"Peregrine Labs"
			]
		},
		{
			label: "Integrators",
			logos: [
				"Hollis & Brandt",
				"Tidewater Partners",
				"Kestrel Group",
				"Marlowe Digital",
				"Osprey Consulting"
			]
		},
		{
			label: "Specialists",
			logos: [
				"Fenwick Analytics",
				"Larchmont",
				"Vireo Data",
				"Ashgrove"
			]
		},
		{
			label: "New entrants",
			logos: [
				"Lumora",
				"Brightkeel",
				"Sablewood",
				"Tessellate AI",
				"Driftline",
				"Orinoco Pay",
				"Halcyon Ledger",
				"Ferro & Finch"
			]
		}
	]
};
/** The largest x in [lo, hi] at which `ok` holds, for `ok` true below some point and false above it; null when none. */
function largest(lo, hi, ok) {
	if (ok(hi)) return hi;
	if (!ok(lo)) return null;
	while (hi - lo > EPS * Math.max(1, hi)) {
		const mid = (lo + hi) / 2;
		if (ok(mid)) lo = mid;
		else hi = mid;
	}
	return lo;
}
/** Text for a name at size `size`; bold when highlighted. */
var nameStyle = (size, bold) => ({
	size,
	bold,
	align: "center"
});
/** The box a name sits in, a pad inside its placeholder. */
var nameBox = (r, size) => {
	const pad = em(size, SPACE.pad);
	return rectAt(r.left + pad, r.top + pad, Math.max(0, r.width - 2 * pad), Math.max(0, r.height - 2 * pad));
};
var fitsAt = (name, bold, w, h, size) => {
	const box = nameBox(rectAt(0, 0, w, h), size);
	const m = measure(name, nameStyle(size, bold), box.width);
	return m.width <= box.width + 1e-6 && m.height <= box.height + 1e-6;
};
/**
* The one font size for names in `w` x `h` placeholders: the largest from `want` down at which every name fits its
* box, wrapped at word breaks; a name that does not fit even at the smallest size is left out of the choice (it drops).
*/
function logoFontSize(names, w, h, want) {
	const shown = names.filter((n) => fitsAt(n.name, n.bold, w, h, 6));
	return largestSize(want, (s) => shown.every((n) => fitsAt(n.name, n.bold, w, h, s))) ?? 6;
}
/** A logo placeholder: a white box with a grey hairline border (an accent border, heavy, when highlighted) named after the logo, its name centred. */
function logoMarks(name, rect, size, highlight, key) {
	const stroke = highlight ? {
		color: highlight,
		weight: STROKE.heavy
	} : {
		color: COLORS.hairline,
		weight: STROKE.grid
	};
	return {
		mark: {
			kind: "rect",
			role: "logo",
			key,
			rect,
			fill: COLORS.paper,
			stroke,
			name
		},
		text: {
			text: name,
			style: {
				...nameStyle(size, !!highlight),
				color: COLORS.ink
			},
			box: nameBox(rect, size),
			ax: .5,
			ay: .5,
			role: "logo-name",
			key
		}
	};
}
/** A logo placeholder in a line of text (a table's logos cell): room for a name on two lines, at the logo aspect. */
function logoSize(fs) {
	const h = 2 * lineHeight(fs) + 2 * em(fs, SPACE.pad);
	return {
		w: SPACE.logo * h,
		h
	};
}
var span = (k, s, gap) => k > 0 ? k * s + (k - 1) * gap : 0;
var rowsOf = (n, k) => k > 0 ? Math.ceil(n / k) : 0;
/**
* The wall at label size `fs`: one placeholder size for every group. Each group takes the logos per row (`perRow`,
* else the count) that gives the largest placeholder at the logo aspect; the placeholder then grows in the direction
* left free to fill the frame, by at most double its aspect either way.
*/
function logoWallLayout(state, fs) {
	const W = state.widthPt;
	const H = state.heightPt;
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const head = {
		size: fs,
		bold: true
	};
	const groups = state.groups;
	const counts = groups.map((g) => g.logos.length);
	const per = state.perRow ? Math.max(1, Math.round(state.perRow)) : null;
	const labelled = groups.some((g) => g.label.trim());
	const rowsLayout = state.layout === "rows";
	const A = SPACE.logo;
	const between = Math.max(0, groups.length - 1) * gap;
	const labelMin = groups.map((g) => g.label.trim() ? longestWord(g.label, head) + 2 * pad : 0);
	const labelW = rowsLayout && labelled ? Math.max(...groups.map((g) => g.label.trim() ? (balanced(g.label, head, 2)?.width ?? lineWidth(g.label, head)) + 2 * pad : 0)) : 0;
	const gridLeft = labelW ? labelW + gap : 0;
	const apart = rowsLayout && (labelled || groups.length > 1) ? gap : 0;
	const labelH = (i, width) => groups[i].label.trim() ? Math.max(lineHeight(fs), measure(groups[i].label, head, Math.max(0, width - 2 * pad)).height) + 2 * pad : 0;
	let headerH = rowsLayout || !labelled ? 0 : lineHeight(fs) + 2 * pad;
	const gridTop = () => headerH ? headerH + gap : 0;
	const perRowAt = (w, h) => {
		const ks = [];
		for (const n of counts) {
			let k;
			if (per) k = Math.min(per, n);
			else if (rowsLayout) {
				const most = Math.min(n, Math.floor((W - gridLeft + gap) / (w + gap) + SLACK));
				k = most > 0 ? Math.ceil(n / rowsOf(n, most)) : 0;
			} else {
				k = null;
				for (let j = 1; j <= n && k === null; j++) if (span(rowsOf(n, j), h, gap) <= H - gridTop() + 1e-6) k = j;
			}
			if (k === null || n > 0 && k < 1) return null;
			ks.push(k);
		}
		return ks;
	};
	const widths = (ks, w) => ks.map((k, i) => Math.max(span(k, w, gap), labelMin[i]));
	const bands = (ks, w, h) => ks.map((k, i) => Math.max(span(rowsOf(counts[i], k), h, gap), labelH(i, labelW)) + apart);
	const fitsWith = (ks, w, h) => rowsLayout ? ks.every((k) => span(k, w, gap) <= W - gridLeft + 1e-6) && bands(ks, w, h).reduce((a, b) => a + b, 0) <= H + 1e-6 : widths(ks, w).reduce((a, b) => a + b, 0) + between <= W + 1e-6 && ks.every((k, i) => span(rowsOf(counts[i], k), h, gap) <= H - gridTop() + 1e-6);
	const ok = (w) => {
		const ks = perRowAt(w, w / A);
		return !!ks && fitsWith(ks, w, w / A);
	};
	let w = 0;
	let ks = [];
	for (let round = 0; round < 32; round++) {
		w = largest(0, W, ok) ?? 0;
		ks = perRowAt(w, w / A) ?? counts.map(() => 0);
		if (rowsLayout || !labelled) break;
		const need = Math.max(0, ...widths(ks, w).map((width, i) => labelH(i, width)));
		if (need <= headerH + 1e-9) break;
		headerH = need;
	}
	const fits = w > 1e-9 && fitsWith(ks, w, w / A);
	const base = w;
	let h = w / A;
	if (fits) {
		const wide = largest(w, W, (x) => fitsWith(ks, x, h)) ?? w;
		const tall = largest(h, H, (y) => fitsWith(ks, w, y)) ?? h;
		w = Math.min(wide, tall * A * 2);
		h = Math.min(tall, w / A * 2);
	}
	const ws = rowsLayout ? groups.map(() => W - gridLeft) : widths(ks, w);
	const xs = rowsLayout ? groups.map(() => gridLeft) : offsets(ws, 0, gap);
	const bs = rowsLayout ? bands(ks, w, h) : groups.map(() => H - gridTop());
	const tops = rowsLayout ? offsets(bs, 0) : groups.map(() => gridTop());
	return {
		fs,
		pad,
		gap,
		base,
		w,
		h,
		ks,
		xs,
		ws,
		tops,
		bs,
		headerH,
		labelW,
		gridLeft,
		apart,
		fits
	};
}
/** Each logo's placeholder: in rows from the top left of its group, a gap apart. */
function logoRects(state, g) {
	return state.groups.flatMap((grp, i) => grp.logos.map((name, j) => {
		const k = g.ks[i];
		return {
			name,
			group: i,
			rect: rectAt(g.xs[i] + j % k * (g.w + g.gap), g.tops[i] + g.apart / 2 + Math.floor(j / k) * (g.h + g.gap), g.w, g.h)
		};
	}));
}
/** A logo wall as a scene: every logo a placeholder of one size, named after the logo, under or beside its group's label. */
function logoWallScene(state) {
	const W = state.widthPt;
	const H = state.heightPt;
	const highlight = new Set(state.highlight);
	const names = state.groups.flatMap((grp) => grp.logos.map((name) => ({
		name,
		bold: highlight.has(name)
	})));
	let g = logoWallLayout(state, largestSize(fontSizeOf(state), (s) => logoWallLayout(state, s).fits) ?? 6);
	let size = logoFontSize(names, g.w, g.h, g.fs);
	for (let round = 0; round < 32 && size < g.fs - 1e-9; round++) {
		const next = logoWallLayout(state, size);
		if (!next.fits) break;
		g = next;
		size = logoFontSize(names, g.w, g.h, g.fs);
	}
	const marks = [frameMark(W, H)];
	const texts = [];
	const dropped = [];
	if (!g.fits) return {
		width: W,
		height: H,
		marks,
		dropped: state.groups.map((grp) => ({
			text: grp.label,
			box: rectAt(0, 0, W, H),
			reason: "no room for the group in the frame"
		}))
	};
	state.groups.forEach((grp, i) => {
		const key = `group:${i}`;
		const label = { size: g.fs };
		if (state.layout === "rows") {
			const rect = rectAt(0, g.tops[i] + g.apart / 2, g.labelW, g.bs[i] - g.apart);
			if (grp.label.trim()) {
				const b = filledLabel(rect, grp.label, label, COLORS.muted, g.pad, "group", key);
				marks.push(b.mark);
				texts.push(b.text);
			}
			const y = g.tops[i] + g.bs[i];
			if (i < state.groups.length - 1) marks.push(line$1({
				x: g.gridLeft,
				y
			}, {
				x: W,
				y
			}, "rule", {
				color: COLORS.hairline,
				weight: STROKE.grid
			}));
		} else if (grp.label.trim()) {
			const b = filledLabel(rectAt(g.xs[i], 0, g.ws[i], g.headerH), grp.label, label, COLORS.muted, g.pad, "group", key);
			marks.push(b.mark);
			texts.push(b.text);
		}
	});
	const logos = logoRects(state, g);
	for (const l of logos) {
		const p = logoMarks(l.name, l.rect, size, highlight.has(l.name) ? state.accentColor : null, `logo:${l.group}:${l.name}`);
		marks.push(p.mark);
		const r = boxText(p.text.text, p.text.style, p.text.box, .5, .5, "logo-name", p.text.key);
		if ("mark" in r) marks.push({
			...r.mark,
			name: `${l.name} name`
		});
		else dropped.push({
			...r.dropped,
			reason: "does not fit its logo box at the smallest size"
		});
	}
	const set = boxTexts(texts);
	return {
		width: W,
		height: H,
		marks: [...marks, ...set.marks],
		dropped: [...dropped, ...set.dropped]
	};
}
function renderLogoWall(slide, state) {
	emit(logoWallScene(state), slide);
}
var logoWallComponent = {
	type: "reducto.logo-wall",
	fallback: (state) => chartFallback(state, (slide) => renderLogoWall(slide, state))
};
// src/core/components/process-flow.ts
/** A pentagon or chevron heading one column of the flow. */
var ProcessStep = strictObject({
	label: string(),
	color: string().optional()
});
/** A row of text boxes under the steps; `title` fills the row title column. */
var ProcessRow = strictObject({
	title: string(),
	cells: array(string())
});
/** A bar above the steps that spans a run of them, such as a phase or a workstream. */
var ProcessGroup = SpanGroup;
/** A label left of a run of rows, such as core processes or support activities; `from` and `to` are row titles. */
var ProcessRowGroup = strictObject({
	label: string(),
	from: string(),
	to: string()
});
var CellFill = _enum([
	"none",
	"accent",
	"tint",
	"grey"
]);
/** One text box over a run of steps in a row, with its own fill; it shows the `from` cell's text. */
var ProcessCell = strictObject({
	row: string(),
	from: string(),
	to: string(),
	fill: CellFill.optional(),
	bold: boolean().optional()
});
var ProcessFlowState = strictObject({
	widthPt: number(),
	heightPt: number(),
	steps: array(ProcessStep),
	rows: array(ProcessRow),
	groups: array(ProcessGroup),
	/** The step in focus: drawn solid, the others tinted. null tints every step. */
	current: string().nullable(),
	numbered: boolean(),
	showRowTitles: boolean(),
	striping: _enum([
		"none",
		"rows",
		"columns"
	]),
	stepColor: string(),
	groupColor: string(),
	/** Text boxes that span steps or have their own fill; the other cells are plain, one per step. */
	cells: array(ProcessCell).optional(),
	/** Label font size in points (14 by default). */
	fontSize: number().optional(),
	/** Labels set on end left of runs of rows, with a bracket; `from` and `to` are row titles. */
	rowGroups: array(ProcessRowGroup).optional(),
	/** What accent-filled cells mean: a square in the accent and this text under the flow. */
	legend: string().optional(),
	datasheet: Datasheet.optional()
});
var DEFAULT_PROCESS_FLOW = {
	widthPt: 864,
	heightPt: 392,
	numbered: true,
	showRowTitles: true,
	striping: "none",
	current: null,
	stepColor: "#A61C1C",
	groupColor: "#7F1D1D",
	steps: [
		{ label: "Diagnose" },
		{ label: "Design" },
		{ label: "Pilot" },
		{ label: "Roll out" },
		{ label: "Sustain" }
	],
	groups: [
		{
			label: "Operating model transformation",
			from: "Diagnose",
			to: "Sustain"
		},
		{
			label: "Phase 1: Strategy",
			from: "Diagnose",
			to: "Design"
		},
		{
			label: "Phase 2: Implementation",
			from: "Pilot",
			to: "Sustain"
		}
	],
	rows: [
		{
			title: "Objectives",
			cells: [
				"Build a fact base on cost, service levels and pain points across all regions",
				"Define the target operating model and a business case the board can sign off",
				"Prove the new model works in two regions before committing to scale",
				"Move every region onto the new model in three waves with no service dip",
				"Lock in the savings and hand ownership to line management"
			]
		},
		{
			title: "Key activities",
			cells: [
				"60+ interviews, data room build, cost and KPI benchmarks against 8 peers",
				"Design workshops with process owners; org, process and IT blueprints",
				"Agile sprints with weekly steering; daily issue log and quick fixes",
				"Wave plans, change agent network, training and cut-over playbooks",
				"Performance dialogues, quarterly reviews, continuous improvement cells"
			]
		},
		{
			title: "Deliverables",
			cells: [
				"Baseline report and opportunity map",
				"Target operating model and signed business case",
				"Pilot results and go / no-go decision",
				"All regions live on the new model",
				"KPI dashboard and handover pack"
			]
		},
		{
			title: "Owners",
			cells: [
				"Core team",
				"Core team, process owners",
				"Pilot region leads",
				"Regional MDs",
				"Line management"
			]
		},
		{
			title: "Timing",
			cells: [
				"Weeks 1–6",
				"Weeks 7–12",
				"Months 4–6",
				"Months 7–15",
				"Month 16 onwards"
			]
		}
	]
};
var CHAIN_STEPS = [
	"Design",
	"Sourcing",
	"Production",
	"Distribution",
	"Retail",
	"After-sales"
];
var SUPPORT = [
	"Brand and marketing",
	"IT and data platforms",
	"People and skills",
	"Finance and procurement"
];
var DEFAULT_VALUE_CHAIN = {
	widthPt: 864,
	heightPt: 392,
	numbered: false,
	showRowTitles: false,
	striping: "none",
	current: null,
	stepColor: "#1F4E79",
	groupColor: "#1F4E79",
	steps: CHAIN_STEPS.map((label) => ({ label })),
	groups: [
		{
			label: "Develop",
			from: "Design",
			to: "Sourcing"
		},
		{
			label: "Make",
			from: "Production",
			to: "Distribution"
		},
		{
			label: "Sell",
			from: "Retail",
			to: "After-sales"
		}
	],
	rows: [
		{
			title: "Plan",
			cells: [
				"Trend scouting and **seasonal ranges**",
				"Supplier scorecards",
				"Capacity planning",
				"Network design",
				"Store clustering",
				"Returns forecasting"
			]
		},
		{
			title: "Execute",
			cells: [
				"Sampling and fit tests",
				"Fabric buying",
				"Cut, sew and finish in **own plants**",
				"Regional hubs and cross-docks",
				"Stores, web shop and marketplaces",
				""
			]
		},
		{
			title: "Control",
			cells: [
				"Range reviews",
				"Audits for labour and quality",
				"Yield and defect tracking",
				"On-time delivery",
				"Sell-through and markdowns",
				"Repair and resale programme"
			]
		},
		...SUPPORT.map((title) => ({
			title,
			cells: [
				title,
				"",
				"",
				"",
				"",
				""
			]
		}))
	],
	cells: [...[
		"Plan",
		"Execute",
		"Control"
	].flatMap((row) => CHAIN_STEPS.map((from) => ({
		row,
		from,
		to: from,
		fill: "tint"
	}))).map((c) => c.row === "Execute" && c.from === "Production" || c.row === "Plan" && c.from === "Retail" ? {
		...c,
		fill: "accent"
	} : c), ...SUPPORT.map((row) => ({
		row,
		from: "Design",
		to: "After-sales",
		fill: "grey"
	}))],
	rowGroups: [{
		label: "Core processes",
		from: "Plan",
		to: "Control"
	}, {
		label: "Support activities",
		from: SUPPORT[0],
		to: SUPPORT.at(-1)
	}],
	legend: "Where the plan concentrates investment"
};
/** Each group's lane: wider groups sit higher, and a group takes the first lane where it overlaps none. */
function groupLanes(state) {
	return lanesOf(state.steps.map((s) => s.label), state.groups);
}
/** A row's text boxes left to right; a format's span wins over the plain cells under it. */
function rowBoxes(state, ri) {
	const row = state.rows[ri];
	const index = new Map(state.steps.map((s, i) => [s.label, i]));
	const owner = Array(state.steps.length);
	for (const format of state.cells ?? []) {
		const i = index.get(format.from);
		const j = index.get(format.to);
		if (format.row !== row.title || i === void 0 || j === void 0) continue;
		const [a, b] = [Math.min(i, j), Math.max(i, j)];
		if (owner.slice(a, b + 1).some(Boolean)) continue;
		const box = {
			a,
			b,
			text: row.cells[a] ?? "",
			format
		};
		owner.fill(box, a, b + 1);
	}
	return state.steps.flatMap((_, i) => {
		const box = owner[i];
		if (!box) return [{
			a: i,
			b: i,
			text: row.cells[i] ?? ""
		}];
		return box.a === i ? [box] : [];
	});
}
var sum$1 = (xs) => xs.reduce((a, b) => a + b, 0);
/** Each row group's run of rows, first to last, in the order given; a group naming a row that is not there is left out. */
function rowGroupRuns(state) {
	const index = new Map(state.rows.map((r, i) => [r.title, i]));
	const runs = [];
	for (const group of state.rowGroups ?? []) {
		const i = index.get(group.from);
		const j = index.get(group.to);
		if (i === void 0 || j === void 0) continue;
		const [a, b] = [Math.min(i, j), Math.max(i, j)];
		if (!runs.some((r) => a <= r.b && b >= r.a)) runs.push({
			group,
			a,
			b
		});
	}
	return runs;
}
/** The legend under the flow: a square in the accent and what accent cells mean. */
var accentLegend = (state, fs) => legend([{
	text: state.legend ?? "",
	color: state.stepColor,
	swatch: "square"
}], fs, state.widthPt, true);
var longestOf = (texts, style) => Math.max(0, ...texts.map((t) => longestWord(t, style)));
var textHeight = (text, style, width) => text.trim() ? measure(text, style, width).height : 0;
/** The flow's geometry at one font size, its rows fitted into `maxHeight` when they can be. */
function layoutAt(state, fs, maxHeight) {
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const plain = {
		size: fs,
		inline: true
	};
	const bold = {
		size: fs,
		bold: true
	};
	const titled = state.showRowTitles && state.rows.length > 0;
	const titles = state.rows.map((r) => r.title);
	const stepH0 = lineHeight(fs) + 2 * pad;
	const badge = state.numbered ? lineHeight(fs) + pad : 0;
	const inset = (i, depth) => chainInset(i, depth, pad, badge);
	let stepH = stepH0;
	let depth = 0;
	let cols = [];
	let titleW = 0;
	let fits = true;
	const runs = rowGroupRuns(state);
	const groupW = runs.length ? lineHeight(fs) + pad : 0;
	const left = runs.length ? groupW + gap : 0;
	for (let round = 0; round < 32; round++) {
		depth = chainDepth(stepH);
		const colTracks = state.steps.map((s, i) => {
			const min = Math.max(longestOf(state.rows.map((r) => r.cells[i] ?? ""), plain) + 2 * pad, longestWord(s.label, bold) + inset(i, depth));
			return {
				min,
				want: min,
				grow: 1
			};
		});
		const all = [...titled ? [{
			min: longestOf(titles, bold) + 2 * pad,
			want: Math.max(...titles.map((t) => lineWidth(t, bold))) + 2 * pad
		}] : [], ...colTracks];
		const room = state.widthPt - left - (all.length - 1) * gap - depth;
		fits = fitsTracks(all, room);
		const sizes = tracks(all, Math.max(0, room));
		titleW = titled ? sizes[0] : 0;
		cols = titled ? sizes.slice(1) : sizes;
		const h = chainHeight(state.steps.map((s) => s.label), {
			xs: [],
			cols,
			fs,
			pad
		}, depth, badge);
		if (h <= stepH + 1e-9) break;
		stepH = h;
	}
	const x0 = left + (titled ? titleW + gap : 0);
	const xs = offsets(cols, x0, gap);
	const spanW = (a, b) => xs[b] + cols[b] - xs[a];
	const lanes = groupLanes(state);
	const laneH = lineHeight(fs) + 2 * pad;
	const stepTop = laneCount(lanes) * (laneH + gap) + badge / 2;
	const rowsTop = stepTop + stepH + gap;
	const rowTracks = state.rows.map((row, ri) => {
		const cells = rowBoxes(state, ri).map((c) => textHeight(c.text, plain, spanW(c.a, c.b) - 2 * pad));
		const title = titled ? textHeight(row.title, bold, titleW - 2 * pad) : 0;
		const h = Math.max(lineHeight(fs), title, ...cells) + 2 * pad;
		return {
			min: h,
			want: h,
			grow: 1
		};
	});
	const groupOf = state.rows.map((_, ri) => runs.findIndex((r) => ri >= r.a && ri <= r.b));
	const air = groupOf.map((g, ri) => ri > 0 && g !== groupOf[ri - 1] ? gap : 0);
	const key = state.legend?.trim() ? accentLegend(state, fs) : null;
	const legendH = key ? key.height + gap : 0;
	const roomH = maxHeight - rowsTop - legendH - sum$1(air);
	if (!fitsTracks(rowTracks, roomH)) fits = false;
	const rowHs = Number.isFinite(roomH) && fitsTracks(rowTracks, roomH) ? tracks(rowTracks, roomH) : rowTracks.map((t) => t.want);
	let y = rowsTop;
	const rowYs = rowHs.map((h, ri) => {
		y += air[ri] + h;
		return y - h;
	});
	const runFits = (r) => lineWidth(r.group.label, {
		size: fs,
		bold: true
	}) <= rowYs[r.b] + rowHs[r.b] - rowYs[r.a] - pad + EPS;
	if (!runs.every(runFits)) fits = false;
	const bottom = (rowYs.length ? rowYs.at(-1) + rowHs.at(-1) : stepTop + stepH) + legendH;
	return {
		fs,
		pad,
		gap,
		inset,
		left,
		groupW,
		runs,
		titleW,
		cols,
		xs,
		spanW,
		depth,
		stepTop,
		stepH,
		laneH,
		badge,
		lanes,
		rowYs,
		rowHs,
		air,
		key,
		legendH,
		runFits,
		bottom,
		fits
	};
}
/**
* Lays out the flow `widthPt` wide in `maxHeight` (its own height by default): columns are as wide as their longest
* word and share the rest, rows are as tall as their wrapped text and share the spare height. The whole flow takes
* the largest font at which it fits.
*/
function processFlowFrame(state, maxHeight = state.heightPt) {
	return layoutAt(state, largestSize(fontSizeOf(state), (s) => layoutAt(state, s, maxHeight).fits) ?? 6, maxHeight);
}
function cellFill(state, box, ri) {
	const fill = box.format?.fill ?? "none";
	if (fill === "accent") return state.stepColor;
	if (fill === "tint") return tint(state.stepColor, OPACITY.tint);
	if (fill === "grey") return COLORS.hairline;
	return (state.striping === "rows" ? ri % 2 === 0 : state.striping === "columns" && box.a % 2 === 0) ? tint(state.stepColor, OPACITY.stripe) : null;
}
var TOGETHER = /* @__PURE__ */ new Set([
	"group",
	"step",
	"cell",
	"row-group"
]);
function processFlowScene(state) {
	const f = processFlowFrame(state);
	const { fs, pad } = f;
	const W = state.widthPt;
	const H = state.heightPt;
	const marks = [frameMark(W, H)];
	const dropped = [];
	const boxed = [];
	const text = (t, style, box, ax, ay, role, key) => {
		if (t.trim()) boxed.push({
			text: t,
			style,
			box,
			ax,
			ay,
			role,
			key
		});
	};
	const ink = (box) => rectAt(box.left + pad, box.top + pad, box.width - 2 * pad, box.height - 2 * pad);
	const groups = groupMarks(f.lanes, f, 0, f.laneH, f.gap, state.groupColor);
	marks.push(...groups.marks);
	boxed.push(...groups.texts);
	state.rows.forEach((row, ri) => {
		const top = f.rowYs[ri];
		const h = f.rowHs[ri];
		if (top + h > H - f.legendH + 1e-9) {
			dropped.push({
				text: row.title,
				box: rectAt(0, top, W, h),
				reason: "no room for the row in the frame"
			});
			return;
		}
		const x0 = f.left + (f.titleW > 0 ? f.titleW + f.gap : 0);
		const boxedRow = (i) => rowBoxes(state, i).some((c) => (c.format?.fill ?? "none") !== "none");
		if (ri > 0 && !f.air[ri] && !(boxedRow(ri) && boxedRow(ri - 1))) marks.push(line$1({
			x: x0,
			y: top
		}, {
			x: W,
			y: top
		}, "rule", {
			color: COLORS.hairline,
			weight: STROKE.leader
		}));
		if (f.titleW > 0) {
			const key = `title:${ri}`;
			const rect = rectAt(f.left, top + pad / 2, f.titleW, h - pad);
			marks.push({
				kind: "rect",
				role: "row-title",
				key,
				rect,
				fill: state.groupColor,
				...rounded(rect, pad)
			});
			text(row.title, {
				size: fs,
				bold: true,
				color: COLORS.onDark
			}, ink(rect), .5, .5, "row-title", key);
		}
		for (const box of rowBoxes(state, ri)) {
			const key = `cell:${ri}:${box.a}`;
			const rect = (box.format?.fill ?? "none") !== "none" ? rectAt(f.xs[box.a], top + pad / 2, f.spanW(box.a, box.b), h - pad) : rectAt(f.xs[box.a], top, f.spanW(box.a, box.b), h);
			const fill = box.text.trim() ? cellFill(state, box, ri) : null;
			if (fill) marks.push({
				kind: "rect",
				role: "cell",
				key,
				rect,
				fill
			});
			const color = box.format?.fill === "accent" ? COLORS.onDark : COLORS.ink;
			text(box.text, {
				size: fs,
				bold: box.format?.bold ?? false,
				inline: true,
				color,
				align: "left"
			}, ink(rect), 0, 0, "cell", key);
		}
	});
	const rotated = /* @__PURE__ */ new Set();
	for (const run of f.runs) {
		const { group, a, b } = run;
		const key = `row-group:${a}`;
		const top = f.rowYs[a];
		const end = f.rowYs[b] + f.rowHs[b];
		if (end > H - f.legendH + 1e-9) continue;
		const bx = f.groupW - pad / 2;
		const tickW = pad / 2;
		marks.push({
			kind: "path",
			role: "bracket",
			key,
			points: [
				{
					x: bx + tickW,
					y: top
				},
				{
					x: bx,
					y: top
				},
				{
					x: bx,
					y: end
				},
				{
					x: bx + tickW,
					y: end
				}
			],
			stroke: {
				color: COLORS.ink,
				weight: STROKE.leader
			}
		});
		const line1 = lineHeight(fs);
		const mid = (top + end) / 2;
		if (!f.runFits(run)) {
			dropped.push({
				text: group.label,
				box: rectAt(0, top, f.groupW, end - top),
				reason: "the row group label is longer than its rows"
			});
			continue;
		}
		text(group.label, {
			size: fs,
			bold: true,
			color: COLORS.ink
		}, rectAt(line1 / 2 - (end - top - pad) / 2, mid - line1 / 2, Math.max(0, end - top - pad), line1), .5, .5, "row-group", key);
		rotated.add(key);
	}
	const chain = chainMarks(state.steps.map((step) => {
		const focus = step.label === state.current;
		return {
			label: step.label,
			fill: focus ? step.color ?? state.stepColor : COLORS.onDark,
			outline: !focus
		};
	}), f, f.stepTop, f.stepH, f.depth, f.badge);
	marks.push(...chain.marks);
	boxed.push(...chain.texts);
	const set = boxTexts(boxed.map((b) => TOGETHER.has(b.role) ? {
		...b,
		sizeGroup: "flow"
	} : b));
	set.marks = set.marks.map((m) => m.role === "row-group" && rotated.has(m.key ?? "") ? {
		...m,
		rotation: -90
	} : m);
	const shared = set.marks.find((m) => TOGETHER.has(m.role ?? ""))?.style.size ?? fs;
	const key = f.key && accentLegend(state, Math.min(fs, shared));
	if (key) marks.push(...key.marks({
		x: f.xs[0] ?? 0,
		y: H - key.height
	}));
	return {
		width: W,
		height: H,
		marks: [...marks, ...set.marks],
		dropped: [...dropped, ...set.dropped]
	};
}
/** Renders a process flow: group bars, a pentagon then chevrons, and rows of text boxes beneath. */
function renderProcessFlow(slide, state) {
	emit(processFlowScene(state), slide);
}
var processFlowComponent = {
	type: "reducto.processFlow",
	fallback: (state) => chartFallback(state, (slide) => renderProcessFlow(slide, state))
};
// src/core/components/sankey.ts
var SankeyLink = strictObject({
	source: string(),
	target: string(),
	value: number().positive()
});
var SankeyState = strictObject({
	widthPt: number(),
	heightPt: number(),
	unitPrefix: string().optional(),
	unitSuffix: string().optional(),
	nodeColors: record(string(), string()).optional(),
	/** Colours for nodes without a nodeColors entry, in order of first appearance. */
	colors: array(string()).optional(),
	links: array(SankeyLink),
	datasheet: Datasheet.optional()
});
var DEFAULT_NODE_COLORS = {
	Cloud: "#1D4ED8",
	Licenses: "#3B82F6",
	Services: "#60A5FA",
	"Total Revenue": "#0F172A",
	"Gross Profit": "#059669",
	COGS: "#DC2626",
	"Operating Profit": "#047857",
	"R&D": "#EF4444",
	"Sales & Mktg": "#F87171",
	"G&A": "#FCA5A5"
};
var FALLBACK_PALETTE = [
	"#1D4ED8",
	"#2563EB",
	"#0F172A",
	"#059669",
	"#DC2626",
	"#047857",
	"#EF4444",
	"#64748B"
];
var DEFAULT_SANKEY = {
	widthPt: 864,
	heightPt: 392,
	unitPrefix: "$",
	unitSuffix: "B",
	links: [
		{
			source: "Cloud",
			target: "Total Revenue",
			value: 68
		},
		{
			source: "Licenses",
			target: "Total Revenue",
			value: 32
		},
		{
			source: "Services",
			target: "Total Revenue",
			value: 20
		},
		{
			source: "Total Revenue",
			target: "Gross Profit",
			value: 86
		},
		{
			source: "Total Revenue",
			target: "COGS",
			value: 34
		},
		{
			source: "Gross Profit",
			target: "Operating Profit",
			value: 28
		},
		{
			source: "Gross Profit",
			target: "R&D",
			value: 22
		},
		{
			source: "Gross Profit",
			target: "Sales & Mktg",
			value: 26
		},
		{
			source: "Gross Profit",
			target: "G&A",
			value: 10
		}
	]
};
/** Each node's column: one past its deepest parent. */
function columnsOf(names, parents) {
	const colOf = /* @__PURE__ */ new Map();
	const depth = (name, trail = /* @__PURE__ */ new Set()) => {
		if (colOf.has(name)) return colOf.get(name);
		if (trail.has(name)) return 0;
		trail.add(name);
		const ps = parents.get(name) ?? [];
		const d = ps.length === 0 ? 0 : Math.max(...ps.map((p) => depth(p, trail) + 1));
		colOf.set(name, d);
		return d;
	};
	for (const n of names) depth(n);
	return colOf;
}
var live = (links) => links.filter((l) => l.value > 0 && l.source.trim() && l.target.trim());
/**
* Nodes in columns by depth, each as tall as its larger side, a column's nodes spread evenly over the plot; the scale
* is the fullest column's. Ribbons leave and enter a node in the order of their far ends, so they do not cross needlessly.
*/
function computeSankey(state, plot = rectAt(0, 0, state.widthPt, state.heightPt), gap = 0) {
	const nodeW = em(14, SPACE.swatch);
	const links = live(state.links);
	const names = [...new Set(links.flatMap((l) => [l.source, l.target]))];
	const sum = (end, n) => links.reduce((s, l) => s + (l[end] === n ? l.value : 0), 0);
	const parents = new Map(names.map((n) => [n, links.filter((l) => l.target === n).map((l) => l.source)]));
	const colOf = columnsOf(names, parents);
	const maxCol = Math.max(1, ...colOf.values());
	const columns = Array.from({ length: maxCol + 1 }, (_, c) => names.filter((n) => colOf.get(n) === c));
	const valueOf = (n) => Math.max(sum("source", n), sum("target", n));
	let scale = 1e400;
	for (const col of columns) {
		const total = col.reduce((s, n) => s + valueOf(n), 0);
		if (total > 0) scale = Math.min(scale, Math.max(0, plot.height - gap * (col.length - 1)) / total);
	}
	if (!Number.isFinite(scale)) scale = 0;
	const nodes = /* @__PURE__ */ new Map();
	columns.forEach((col, c) => {
		const x = plot.left + c / maxCol * (plot.width - nodeW);
		const used = col.reduce((s, n) => s + valueOf(n) * scale, 0) + gap * (col.length - 1);
		let y = plot.top + (plot.height - used) / 2;
		for (const name of col) {
			const h = valueOf(name) * scale;
			nodes.set(name, {
				name,
				col: c,
				value: valueOf(name),
				rect: rectAt(x, y, nodeW, h),
				sources: parents.get(name).length
			});
			y += h + gap;
		}
	});
	const slots = /* @__PURE__ */ new Map();
	const cursor = /* @__PURE__ */ new Map();
	const stack = (end, far) => {
		const at = /* @__PURE__ */ new Map();
		for (const l of [...links].sort((a, b) => nodes.get(a[far]).rect.top - nodes.get(b[far]).rect.top)) {
			const k = `${end}:${l[end]}`;
			const y = cursor.get(k) ?? nodes.get(l[end]).rect.top;
			at.set(l, y);
			cursor.set(k, y + l.value * scale);
		}
		return at;
	};
	const out = stack("source", "target");
	const into = stack("target", "source");
	for (const l of links) slots.set(l, {
		y0: out.get(l),
		y1: into.get(l),
		thick: l.value * scale
	});
	return {
		nodes,
		nodeW,
		maxCol,
		scale,
		slots
	};
}
function sankeyScene(state) {
	const W = state.widthPt;
	const H = state.heightPt;
	const fs = 14;
	const pad = em(fs, SPACE.pad);
	const decimals = dataDecimals(state.links.map((l) => l.value));
	const fmt = (v) => fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", decimals);
	const style = {
		size: fs,
		bold: true
	};
	const pre = computeSankey(state);
	const labelOf = (n) => `${n.name}\n${fmt(n.value)}`;
	const widest = (col) => Math.max(0, ...[...pre.nodes.values()].filter((n) => n.col === col).map((n) => measure(labelOf(n), style).width));
	const side = W * (1 - SPACE.plotShare) / 2;
	const left = Math.min(side, widest(0) + pad);
	const right = Math.min(side, widest(pre.maxCol) + pad);
	const band = pre.maxCol >= 2 ? lineHeight(fs) + pad : 0;
	const { nodes, nodeW, maxCol, slots } = computeSankey(state, rectAt(left, band, Math.max(0, W - left - right), Math.max(0, H - 2 * band)), Math.max(em(fs, SPACE.gap), band + pad));
	const palette = {
		...state.colors ? {} : DEFAULT_NODE_COLORS,
		...state.nodeColors
	};
	const fallback = state.colors?.length ? state.colors : FALLBACK_PALETTE;
	let next = 0;
	const colorOf = (name) => palette[name] ??= fallback[next++ % fallback.length];
	const marks = [frameMark(W, H)];
	for (const [link, slot] of slots) {
		const src = nodes.get(link.source);
		const dst = nodes.get(link.target);
		const x0 = src.rect.left + nodeW;
		const x1 = dst.rect.left;
		const mx = (x0 + x1) / 2;
		const edge = (y0, y1) => cubic({
			x: x0,
			y: y0
		}, {
			x: mx,
			y: y0
		}, {
			x: mx,
			y: y1
		}, {
			x: x1,
			y: y1
		}, 16);
		const top = edge(slot.y0, slot.y1);
		const bottom = edge(slot.y0 + slot.thick, slot.y1 + slot.thick).reverse();
		const color = colorOf(dst.sources === 1 ? dst.name : src.name);
		marks.push({
			kind: "path",
			role: "ribbon",
			key: `${link.source}>${link.target}`,
			points: [...top, ...bottom],
			fill: color,
			opacity: OPACITY.ribbon,
			obstacle: "hard"
		});
	}
	for (const n of nodes.values()) marks.push({
		kind: "rect",
		role: "node",
		key: n.name,
		rect: n.rect,
		fill: colorOf(n.name)
	});
	const order = (n) => n.col === 0 ? [
		"left",
		"right",
		"above",
		"below"
	] : n.col === maxCol ? [
		"right",
		"left",
		"above",
		"below"
	] : [
		"above",
		"below",
		"right",
		"left"
	];
	const placed = place([...nodes.values()].map((n) => {
		const shapes = sizesFor(fs).flatMap((size) => [measure(labelOf(n), {
			...style,
			size
		}), measure(`${n.name} ${fmt(n.value)}`, {
			...style,
			size
		})]);
		const candidates = besides(n.rect, shapes.map((m, rank) => ({
			...m,
			rank
		})), fs, [...order(n)]);
		return {
			id: n.name,
			text: labelOf(n),
			key: n.name,
			color: COLORS.ink,
			bold: true,
			candidates
		};
	}), marks, rectAt(0, 0, W, H), fs);
	marks.push(...labelMarks(placed));
	return {
		width: W,
		height: H,
		marks,
		dropped: placed.dropped
	};
}
function renderSankey(slide, state) {
	emit(sankeyScene(state), slide);
}
var sankeyComponent = {
	type: "reducto.sankey",
	fallback: (state) => chartFallback(state, (slide) => renderSankey(slide, state))
};
// src/core/components/table.ts
var HARVEY_GLYPH_FILL = Object.fromEntries(HARVEY_GLYPHS.map((g, i) => [g, i / QUARTERS]));
/**
* What a cell shows (its content type); `auto` reads each cell's value. `bullets` is one bullet per line, `rating`
* a block arrow, `tick` a bare check mark, `logos` a logo placeholder per line, flowing left to right.
*/
var TableCellKind = _enum([
	"text",
	"number",
	"harvey",
	"check",
	"bar",
	"bullets",
	"rating",
	"tick",
	"logos",
	"auto"
]);
/** A cell's resolved type, after `auto` and per-cell overrides. */
var CellKind = TableCellKind.exclude(["auto"]);
var RATINGS = _enum([
	"negative",
	"medium-low",
	"neutral",
	"medium-high",
	"positive"
]).options;
var TableColumn = strictObject({
	header: string(),
	kind: TableCellKind,
	prefix: string().optional(),
	suffix: string().optional(),
	decimals: number().optional(),
	/**
	* A relative width (weights 3 and 1 give a column three times as wide); wins over the width from the content.
	* Once any column has one, a column without one counts as 1. A column never gets narrower than its longest word.
	*/
	width: number().positive().optional()
});
var TableValue = union([
	string(),
	number(),
	boolean(),
	_null()
]);
/** A header bar over a run of columns, above the column headers; `from` and `to` are column headers. */
var TableGroup = SpanGroup;
var TableState = strictObject({
	widthPt: number(),
	heightPt: number(),
	/**
	* Label font size in points (14 by default), which symbols and bars scale with. `"fit"`
	* takes the largest size at which the table fills its frame with double-spaced rows.
	*/
	fontSize: union([number(), literal("fit")]).optional(),
	/** A column whose header is empty joins the header of the column to its left: one bar, rule or chevron over both. */
	columns: array(TableColumn),
	/**
	* One entry per row, one value per column. A `harvey` cell takes a whole number of quarters, 0 to 4,
	* or a glyph ○◔◑◕●; a `check` or `tick` cell takes true or false; a `bar` cell takes a number; a `bullets` cell
	* one bullet per line; a `logos` cell one company name per line; a `rating` cell negative, medium-low, neutral, medium-high or positive. `**words**` in
	* text, bullets and row headers are bold.
	*/
	rows: array(array(TableValue)),
	/** Harvey ball fill, tick colour, header rule, row header blocks and group bars. */
	accentColor: string(),
	barColor: string(),
	/** The first column: plain text, blocks filled with the accent (white bold text), or a light tint of it (bold text). */
	rowHeader: _enum([
		"plain",
		"block",
		"tint"
	]).optional(),
	/** Column headers: bold text over a rule, grey bars, or a chain of a pentagon then chevrons after the first column. */
	header: _enum([
		"rule",
		"bar",
		"chevron"
	]).optional(),
	/** Header bars over runs of columns. */
	groups: array(TableGroup).optional(),
	/** Lines between rows. */
	rules: _enum([
		"solid",
		"dashed",
		"none"
	]).optional(),
	/** The rating legend under a table with a rating column (on by default). */
	legend: boolean().optional(),
	/** Per-cell number formats that win over the column's, keyed by the exported `cellKey(row label, header)`. */
	cellFormats: record(string(), UnitFormat).optional(),
	/** Per-cell types that win over the column's, keyed by the exported `cellKey(row label, header)`. */
	cellKinds: record(string(), CellKind).optional(),
	datasheet: Datasheet.optional()
});
/** Row label (first column) and header, so an override follows its cell when rows move. */
var cellKey = (row, header) => `${row}\u0001${header}`;
var DEFAULT_TABLE = {
	widthPt: 864,
	heightPt: 392,
	accentColor: "#000000",
	barColor: "#D9D9D9",
	columns: [
		{
			header: "Player",
			kind: "text"
		},
		{
			header: "Revenue (€m, 2024)",
			kind: "bar"
		},
		{
			header: "Growth",
			kind: "number",
			suffix: "%",
			decimals: 1
		},
		{
			header: "Digital maturity",
			kind: "auto"
		},
		{
			header: "Advisory",
			kind: "check"
		},
		{
			header: "Cloud offering",
			kind: "check"
		}
	],
	rows: [
		[
			"Allfunds",
			612,
			8.4,
			"●",
			true,
			true
		],
		[
			"Banca Generali",
			478,
			6.1,
			"◕",
			true,
			false
		],
		[
			"Fineco",
			401,
			11.2,
			"●",
			false,
			true
		],
		[
			"Mediolanum",
			356,
			4.3,
			"◑",
			true,
			false
		],
		[
			"Azimut",
			289,
			3.7,
			"◑",
			true,
			false
		],
		[
			"Moltiply",
			214,
			14.6,
			"◕",
			false,
			true
		],
		[
			"Other players",
			198,
			1.2,
			"n/a",
			"☐",
			"☐"
		]
	]
};
var DEFAULT_TRENDS_TABLE = {
	widthPt: 864,
	heightPt: 392,
	accentColor: "#000000",
	barColor: "#D9D9D9",
	rowHeader: "block",
	header: "bar",
	rules: "dashed",
	columns: [
		{
			header: "",
			kind: "text",
			width: 1
		},
		{
			header: "Market trends",
			kind: "bullets",
			width: 3
		},
		{
			header: "Impact on store operations",
			kind: "bullets",
			width: 2
		},
		{
			header: "",
			kind: "rating",
			width: .5
		}
	],
	rows: [
		[
			"Online grocery",
			"Online share of grocery sales keeps rising, **about 2 points a year** to 2030\nRapid delivery grows fastest in **large cities**",
			"**Back rooms turn into picking hubs** for online orders",
			"medium-low"
		],
		[
			"Private label",
			"Own brands pass **40% of volume** as shoppers trade down\nPremium own-brand ranges win share from mid-tier brands",
			"**Higher margin per basket**, but more supplier management",
			"positive"
		],
		[
			"Price sensitivity",
			"Shoppers compare prices across **three or more chains** each month",
			"Promotions lose effect; **everyday low prices** expected",
			"negative"
		],
		[
			"Fresh and local",
			"Demand for **regional produce** rises in every age group\nShorter supply chains favour stores with own sourcing teams",
			"More **store-level ordering** and waste control",
			"medium-high"
		],
		[
			"Store automation",
			"Self-checkout and **electronic shelf labels** reach most large stores by 2028",
			"Staff time shifts from tills to **service and replenishment**",
			"positive"
		],
		[
			"Energy costs",
			"Energy stays at **twice its 2019 level** for refrigeration and lighting",
			"Pressure on **small-format** profitability",
			"neutral"
		]
	]
};
var DEFAULT_TICK_MATRIX = {
	widthPt: 864,
	heightPt: 392,
	accentColor: "#A61C1C",
	barColor: "#D9D9D9",
	rowHeader: "tint",
	header: "chevron",
	rules: "dashed",
	columns: [
		{
			header: "Player",
			kind: "text",
			width: 2
		},
		{
			header: "First mile",
			kind: "tick",
			width: 1
		},
		{
			header: "Linehaul",
			kind: "tick",
			width: 1
		},
		{
			header: "Cross-dock",
			kind: "tick",
			width: 1
		},
		{
			header: "Warehousing",
			kind: "tick",
			width: 1
		},
		{
			header: "Last mile",
			kind: "tick",
			width: 1
		},
		{
			header: "Returns",
			kind: "tick",
			width: 1
		},
		{
			header: "Customs",
			kind: "tick",
			width: 1
		}
	],
	groups: [{
		label: "Network services",
		from: "First mile",
		to: "Cross-dock"
	}, {
		label: "Contract logistics",
		from: "Warehousing",
		to: "Customs"
	}],
	rows: [
		[
			"Harbourline Logistics",
			true,
			true,
			true,
			true,
			true,
			true,
			true
		],
		[
			"Nordvik Freight",
			true,
			true,
			true,
			false,
			false,
			false,
			true
		],
		[
			"Cobalt Parcel",
			false,
			false,
			true,
			false,
			true,
			true,
			false
		],
		[
			"Tern Supply Chain",
			false,
			false,
			false,
			true,
			true,
			true,
			false
		],
		[
			"Meridian 3PL",
			false,
			true,
			false,
			true,
			false,
			true,
			true
		],
		[
			"Regional hauliers",
			true,
			true,
			false,
			false,
			true,
			false,
			false
		]
	]
};
var isNum = (v) => typeof v === "number" && Number.isFinite(v);
var isHarveyGlyph = (v) => typeof v === "string" && v.trim() in HARVEY_GLYPH_FILL;
/** A glyph ○◔◑◕●, a whole number of quarters 0..4, or a fractional 0..1 share. */
function harveyFraction(v) {
	if (typeof v === "string") return HARVEY_GLYPH_FILL[v.trim()] ?? 0;
	if (!isNum(v)) return 0;
	return Math.max(0, Math.min(1, Number.isInteger(v) ? v / QUARTERS : v));
}
var CHECK_YES = /* @__PURE__ */ new Set([
	"true",
	"yes",
	"y",
	"v",
	"✓",
	"✔",
	"☑"
]);
var CHECK_NO = /* @__PURE__ */ new Set([
	"false",
	"no",
	"n",
	"x",
	"✗",
	"✘",
	"☒"
]);
var CHECK_EMPTY = /* @__PURE__ */ new Set(["☐", "□"]);
var CHECK_CODES = {
	"0": null,
	"1": true,
	"2": false
};
var checkWord = (v) => String(v ?? "").trim().toLowerCase();
/** A checkbox word or mark; the codes 0, 1 and 2 count only in a checkbox column. */
var isCheckValue = (v) => typeof v === "boolean" || typeof v === "string" && (CHECK_YES.has(checkWord(v)) || CHECK_NO.has(checkWord(v)) || CHECK_EMPTY.has(v.trim()));
/** A checkbox state as 1, 2 and 0: true is a tick, false a cross, null an empty box. */
function checkState(v) {
	if (typeof v === "boolean") return v;
	const t = checkWord(v);
	if (t in CHECK_CODES) return CHECK_CODES[t];
	if (CHECK_YES.has(t)) return true;
	if (CHECK_NO.has(t)) return false;
	return null;
}
/** A rating word: negative, medium-low, neutral, medium-high or positive (any case, a space for the hyphen); null otherwise. */
function ratingOf(v) {
	const t = checkWord(v).replace(/\s+/g, "-");
	return RATINGS.includes(t) ? t : null;
}
/** A bullets cell's items: one per line, any typed bullet dropped. */
var bulletItems = (v) => String(v ?? "").split(/\r?\n/).map((l) => l.trim().replace(/^[•▪\-–]\s+/, "")).filter(Boolean);
/** A logos cell's names: one per line. */
var logoNames = (v) => String(v ?? "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
/** What an `auto` cell shows, from its value. */
function autoKind(v) {
	if (isHarveyGlyph(v)) return "harvey";
	if (isCheckValue(v)) return "check";
	return isNum(v) ? "number" : "text";
}
/** A cell's type: its override, else its column's, with `auto` read from the value. */
function resolveKind(state, ri, ci) {
	const col = state.columns[ci];
	const row = state.rows[ri] ?? [];
	const kind = state.cellKinds?.[cellKey(String(row[0] ?? ""), col.header)] ?? col.kind;
	return kind === "auto" ? autoKind(row[ci] ?? null) : kind;
}
/** A cell's column with the cell's own number format laid over it. */
function cellColumn(state, ri, ci) {
	const col = state.columns[ci];
	const own = state.cellFormats?.[cellKey(String(state.rows[ri]?.[0] ?? ""), col.header)];
	return own ? {
		...col,
		...own
	} : col;
}
/** Sets one cell's value; null empties it. */
function setTableCell(state, ri, ci, v) {
	const rows = state.rows.map((r, i) => i === ri ? r.map((x, j) => j === ci ? v : x) : r);
	return {
		...state,
		rows
	};
}
function cellText(col, v, kind = col.kind) {
	if (v == null || v === "") return "";
	if (kind === "number" || kind === "bar") return isNum(v) ? fmtVal(v, col.prefix ?? "", col.suffix ?? "", col.decimals) : String(v);
	return String(v);
}
var sum = (xs) => xs.reduce((a, b) => a + b, 0);
var isSymbol = (k) => k === "harvey" || k === "check" || k === "rating" || k === "tick";
var RATING_LABEL = {
	negative: "Negative",
	"medium-low": "Medium-low",
	neutral: "Neutral",
	"medium-high": "Medium-high",
	positive: "Positive"
};
/** The rating legend: an arrow and a name per rating, in one row (or more when the frame is narrow). */
var ratingLegend = (fs, width) => legend(RATINGS.map((r) => ({
	text: RATING_LABEL[r],
	color: COLORS.ink,
	swatch: "square",
	draw: (c, d) => ratingMarks(c, d, r, `legend:${r}`)
})), fs, width, true);
/**
* Each column's width: from its content, or, once any column has a `width` (the others then count as 1), its share
* by weight of the room; a column too narrow for its longest word keeps that width and the rest share the remainder.
*/
function columnWidths(state, cols, room) {
	if (!state.columns.some((c) => c.width) || !fitsTracks(cols, room)) return tracks(cols, room);
	const weights = state.columns.map((c) => c.width ?? 1);
	const open = new Set(weights.map((_, i) => i));
	const out = cols.map(() => 0);
	let left = room;
	for (let changed = true; changed;) {
		changed = false;
		const total = sum([...open].map((i) => weights[i]));
		for (const i of open) if (left * weights[i] / total < cols[i].min) {
			out[i] = cols[i].min;
			left -= cols[i].min;
			open.delete(i);
			changed = true;
		}
		if (!changed) for (const i of open) out[i] = left * weights[i] / total;
	}
	return out;
}
/**
* The column headers as runs: a column whose header is empty joins the run to its left. The first column starts a
* run, and so does the second under a chevron header, since the chain starts there.
*/
function headerRuns(state) {
	const chevron = (state.header ?? "rule") === "chevron";
	const runs = [];
	state.columns.forEach((c, ci) => {
		const last = runs.at(-1);
		if (last && !c.header.trim() && !(chevron && ci === 1)) last.b = ci;
		else runs.push({
			a: ci,
			b: ci,
			label: c.header
		});
	});
	return runs;
}
/** A symbol's side in a cell: a rating arrow one and a half line heights, a tick one line height, others one em. */
var symbolSide = (kind, fs) => em(fs, kind === "rating" ? SPACE.rating : kind === "tick" ? SPACE.tickMark : SPACE.symbol);
/**
* Columns sized from their content (a column never breaks a word; spare width goes to bar columns, or to every
* column when there are none, or to the columns with a `width`), group bars and the header over the rows, rows as tall
* as their content plus `rowPad` em above and below and stretched to fill the frame, the rating legend under them.
*/
function tableLayout(state, cells, fs, rowPad = SPACE.pad) {
	const pad = em(fs, SPACE.pad);
	const gap = em(fs, SPACE.gap);
	const sym = em(fs, SPACE.symbol);
	const indent = em(fs, SPACE.bullet);
	const header = state.header ?? "rule";
	const rowHeader = state.rowHeader ?? "plain";
	const chevron = header === "chevron";
	const head = {
		size: fs,
		bold: true
	};
	const style = (ci) => ({
		size: fs,
		inline: true,
		bold: ci === 0 && rowHeader !== "plain"
	});
	const colGap = header !== "rule" || rowHeader === "block" ? gap : 0;
	const isBar = state.columns.map((_, ci) => cells.some((r) => r[ci].kind === "bar"));
	const anyBar = isBar.includes(true);
	const logo = logoSize(fs);
	const logoRow = (k) => k > 0 ? k * logo.w + (k - 1) * gap : 0;
	const extents = state.columns.map((_, ci) => cells.map((r) => {
		const c = r[ci];
		if (isSymbol(c.kind)) return [symbolSide(c.kind, fs), symbolSide(c.kind, fs)];
		if (c.kind === "text") return [longestWord(c.text, style(ci)), lineWidth(c.text, style(ci))];
		if (c.kind === "logos") return [logo.w, logoRow(c.items.length)];
		if (c.kind === "bullets") return [indent + Math.max(0, ...c.items.map((t) => longestWord(t, style(ci)))), indent + Math.max(0, ...c.items.map((t) => lineWidth(t, style(ci))))];
		const w = lineWidth(c.text, style(ci)) + (c.kind === "bar" ? pad + sym : 0);
		return [w, w];
	}));
	let [depth, stepH] = [0, 0];
	let widths = [];
	let cols = [];
	let xs = [];
	const runs = headerRuns(state);
	const chainRuns = chevron ? runs.filter((r) => r.a > 0) : [];
	const spanW = (r) => xs[r.b] + widths[r.b] - xs[r.a];
	const room = () => state.widthPt - (state.columns.length - 1) * colGap - (chevron ? depth : 0);
	for (let round = 0; round < 32; round++) {
		cols = state.columns.map((_, ci) => {
			const label = runs.find((r) => r.a === ci)?.label ?? "";
			const k = chainRuns.findIndex((r) => r.a === ci);
			const inset = k >= 0 ? chainInset(k, depth, pad, 0) + pad : 2 * pad;
			const hmin = label.trim() ? longestWord(label, head) + inset : 0;
			const hwant = label.trim() ? (balanced(label, head, 2)?.width ?? lineWidth(label, head)) + inset : 0;
			const min = Math.max(hmin, ...extents[ci].map((e) => e[0] + 2 * pad));
			return {
				min,
				want: Math.max(min, hwant, ...extents[ci].map((e) => e[1] + 2 * pad)),
				grow: !anyBar || isBar[ci] ? 1 : 0
			};
		});
		widths = columnWidths(state, cols, room());
		xs = offsets(widths, 0, colGap);
		if (!chevron) break;
		const h = chainHeight(chainRuns.map((r) => r.label), {
			xs: [],
			cols: chainRuns.map(spanW),
			fs,
			pad
		}, depth, 0);
		if (h <= stepH + 1e-9) break;
		stepH = h;
		depth = chainDepth(h);
	}
	const inner = (ci) => Math.max(0, widths[ci] - 2 * pad);
	const logosPerRow = (ci) => Math.max(1, Math.floor((inner(ci) + gap) / (logo.w + gap) + SLACK));
	const logosHeight = (n, ci) => {
		const k = Math.ceil(n / logosPerRow(ci));
		return k > 0 ? k * logo.h + (k - 1) * gap : 0;
	};
	const lanes = lanesOf(state.columns.map((c) => c.header), state.groups ?? []);
	const laneH = lineHeight(fs) + 2 * pad;
	const headTop = laneCount(lanes) * (laneH + gap);
	const headText = Math.max(0, ...runs.map((r) => chevron && r.a > 0 ? 0 : measure(r.label, head, Math.max(0, spanW(r) - 2 * pad)).height));
	const headerH = header === "rule" ? headText + pad : Math.max(stepH, headText + 2 * pad);
	const rowsTop = headTop + headerH + (header === "rule" ? 0 : gap);
	const bulletsHeight = (items, ci) => sum(items.map((t) => measure(t, style(ci), inner(ci) - indent).height)) + Math.max(0, items.length - 1) * pad;
	const apart = rowHeader === "plain" ? 0 : gap;
	const rows = cells.map((r) => {
		const row = Math.max(lineHeight(fs), ...r.map((c, ci) => isSymbol(c.kind) ? symbolSide(c.kind, fs) : c.kind === "text" ? measure(c.text, style(ci), inner(ci)).height : c.kind === "bullets" ? bulletsHeight(c.items, ci) : c.kind === "logos" ? logosHeight(c.items.length, ci) : 0)) + 2 * em(fs, rowPad) + apart;
		return {
			min: row,
			want: row,
			grow: 1
		};
	});
	const key = state.legend !== false && cells.some((r) => r.some((c) => c.kind === "rating")) ? ratingLegend(fs, state.widthPt) : null;
	const legendH = key ? key.height + gap : 0;
	const roomH = state.heightPt - rowsTop - legendH;
	const fits = fitsTracks(cols, room()) && sum(rows.map((r) => r.min)) <= roomH && (!key || key.width <= state.widthPt + 1e-9);
	let kept = rows.length;
	while (kept > 0 && sum(rows.slice(0, kept).map((r) => r.min)) > roomH + 1e-9) kept--;
	const heights = [...tracks(rows.slice(0, kept), Math.max(0, roomH)), ...rows.slice(kept).map((r) => r.min)];
	return {
		bottom: state.heightPt - legendH,
		fs,
		pad,
		gap,
		sym,
		indent,
		logo,
		logosPerRow,
		logosHeight,
		style,
		header,
		rowHeader,
		apart,
		xs,
		widths,
		runs,
		chainRuns,
		spanW,
		depth,
		lanes,
		laneH,
		headTop,
		headerH,
		tops: offsets(heights, rowsTop),
		heights,
		isBar,
		key,
		fits
	};
}
/** Builds each cell from its value and type. */
function tableCells(state) {
	return state.rows.map((row, ri) => state.columns.map((_, ci) => {
		const kind = resolveKind(state, ri, ci);
		const v = row[ci] ?? null;
		return {
			kind,
			v,
			text: cellText(cellColumn(state, ri, ci), v, kind),
			items: kind === "bullets" ? bulletItems(v) : kind === "logos" ? logoNames(v) : []
		};
	}));
}
/**
* A table as a scene: auto-sized text and bullet cells, Harvey balls, checkboxes, ticks, rating arrows and inline
* bars, under a ruled, barred or chevron header and optional group bars.
*/
function tableScene(state) {
	const W = state.widthPt;
	const H = state.heightPt;
	const cells = tableCells(state);
	const { fontSize } = state;
	const want = fontSize === "fit" ? H / (cells.length + 1) / LINE_HEIGHT : fontSizeOf({ fontSize });
	const fs = (fontSize === "fit" ? largestSize(want, (s) => tableLayout(state, cells, s, SPACE.rowAir).fits) : null) ?? largestSize(want, (s) => tableLayout(state, cells, s).fits) ?? 6;
	const g = tableLayout(state, cells, fs);
	const marks = [frameMark(W, H)];
	const dropped = [];
	const boxed = [];
	const text = (t, style, box, ax, ay, role, key, color = COLORS.ink) => {
		if (!t) return;
		const r = boxText(t, {
			...style,
			color
		}, box, ax, ay, role, key);
		if ("mark" in r) marks.push(r.mark);
		else dropped.push(r.dropped);
	};
	const filled = ({ mark, text: t }) => {
		marks.push(mark);
		text(t.text, t.style, t.box, t.ax, t.ay, t.role, t.key ?? "", t.style.color);
	};
	const ALIGN = {
		left: 0,
		center: .5,
		right: 1
	};
	const columns = {
		xs: g.xs,
		cols: g.widths,
		fs,
		pad: g.pad
	};
	const inkBox = (r) => rectAt(r.left + g.pad, r.top + g.pad, Math.max(0, r.width - 2 * g.pad), Math.max(0, r.height - 2 * g.pad));
	const blockFill = g.rowHeader === "block" ? state.accentColor : tint(state.accentColor, OPACITY.tint);
	const groups = groupMarks(g.lanes, columns, 0, g.laneH, g.gap, state.accentColor);
	marks.push(...groups.marks);
	boxed.push(...groups.texts);
	if (g.chainRuns.length) {
		const chain = chainMarks(g.chainRuns.map((r) => ({
			label: r.label,
			fill: state.accentColor,
			outline: false
		})), {
			...columns,
			xs: g.chainRuns.map((r) => g.xs[r.a]),
			cols: g.chainRuns.map(g.spanW)
		}, g.headTop, g.headerH, g.depth, 0);
		marks.push(...chain.marks);
		boxed.push(...chain.texts);
	}
	g.runs.forEach((run) => {
		const ci = run.a;
		if (g.header === "chevron" && ci > 0) return;
		const rect = rectAt(g.xs[ci], g.headTop, g.spanW(run), g.headerH);
		const key = `header:${ci}`;
		if (g.header === "rule") {
			const align = ci === 0 ? "left" : state.columns[ci].kind === "number" && run.b === ci ? "right" : "center";
			const box = rectAt(rect.left + g.pad, rect.top, Math.max(0, rect.width - 2 * g.pad), rect.height - g.pad);
			text(run.label, {
				size: fs,
				bold: true,
				align
			}, box, ALIGN[align], 1, "header", key);
			return;
		}
		if (!run.label.trim()) return;
		const fill = ci === 0 && g.rowHeader !== "plain" ? blockFill : g.header === "bar" ? COLORS.muted : null;
		if (fill) filled(filledLabel(rect, run.label, { size: fs }, fill, g.pad, "header", key));
		else text(run.label, {
			size: fs,
			bold: true,
			align: "left"
		}, inkBox(rect), 0, 1, "header", key);
	});
	if (g.header === "rule") {
		const y = g.headTop + g.headerH;
		marks.push(line$1({
			x: 0,
			y
		}, {
			x: W,
			y
		}, "rule", {
			color: state.accentColor,
			weight: STROKE.axis
		}));
	}
	const bars = state.columns.map((_, ci) => {
		if (!g.isBar[ci]) return null;
		const vals = cells.map((r) => r[ci]).filter((c) => c.kind === "bar");
		const nums = vals.map((c) => isNum(c.v) ? c.v : 0);
		const labelW = Math.max(0, ...vals.map((c) => lineWidth(c.text, { size: fs })));
		const neg = Math.max(0, ...nums.map((v) => -v));
		const span = Math.max(0, g.widths[ci] - 2 * g.pad - g.pad - labelW);
		const range = Math.max(0, ...nums) + neg;
		const unit = range > 0 ? span / range : 0;
		return {
			labelW,
			unit,
			zero: g.xs[ci] + g.pad + neg * unit
		};
	});
	const logoFs = state.columns.map((_, ci) => {
		const names = cells.flatMap((r) => r[ci].kind === "logos" ? r[ci].items : []);
		return names.length ? logoFontSize(names.map((name) => ({
			name,
			bold: false
		})), g.logo.w, g.logo.h, fs) : fs;
	});
	const rules = state.rules ?? "solid";
	const ruleX = g.rowHeader === "block" ? g.xs[1] ?? 0 : 0;
	cells.forEach((row, ri) => {
		if (g.tops[ri] + g.heights[ri] > g.bottom + 1e-9) {
			dropped.push({
				text: String(state.rows[ri]?.[0] ?? ""),
				box: rectAt(0, g.tops[ri], W, g.heights[ri]),
				reason: "no room for the row in the frame"
			});
			return;
		}
		const top = g.tops[ri] + g.apart / 2;
		const h = g.heights[ri] - g.apart;
		row.forEach((c, ci) => {
			const key = `cell:${ri}:${ci}`;
			const x = g.xs[ci] + (g.header === "chevron" && ci > 0 ? g.depth / 2 : 0);
			const w = g.widths[ci];
			const centre = {
				x: x + w / 2,
				y: top + h / 2
			};
			const d = Math.max(0, Math.min(symbolSide(c.kind, fs), h - 2 * g.pad, w - 2 * g.pad));
			const style = g.style(ci);
			if (ci === 0 && g.rowHeader !== "plain") filled(filledLabel(rectAt(x, top, w, h), c.text, style, blockFill, g.pad, "row-header", key));
			else if (c.kind === "harvey") {
				if (c.v != null && c.v !== "") marks.push(...harveyMarks(centre, d, harveyFraction(c.v), state.accentColor, key));
			} else if (c.kind === "check") marks.push(...checkMarks(centre, d, checkState(c.v), COLORS.ink, key));
			else if (c.kind === "tick") {
				if (checkState(c.v) === true) marks.push(...tickMarks(centre, d, state.accentColor, key));
			} else if (c.kind === "rating") {
				const r = ratingOf(c.v);
				if (r) marks.push(...ratingMarks(centre, d, r, key));
			} else if (c.kind === "bullets") {
				const iw = Math.max(0, w - 2 * g.pad - g.indent);
				const ms = c.items.map((t) => measure(t, style, iw));
				let y = top + (h - sum(ms.map((m) => m.height)) - Math.max(0, ms.length - 1) * g.pad) / 2;
				ms.forEach((m, i) => {
					text("•", {
						size: fs,
						align: "left"
					}, rectAt(x + g.pad, y, g.indent, lineHeight(fs)), 0, 0, "bullet", `${key}:${i}`);
					text(c.items[i], {
						...style,
						align: "left"
					}, rectAt(x + g.pad + g.indent, y, iw, m.height), 0, 0, "cell", `${key}:${i}`);
					y += m.height + g.pad;
				});
			} else if (c.kind === "logos") {
				const k = g.logosPerRow(ci);
				const y0 = top + (h - g.logosHeight(c.items.length, ci)) / 2;
				c.items.forEach((name, i) => {
					const p = logoMarks(name, rectAt(x + g.pad + i % k * (g.logo.w + g.gap), y0 + Math.floor(i / k) * (g.logo.h + g.gap), g.logo.w, g.logo.h), logoFs[ci], null, `${key}:${i}`);
					marks.push(p.mark);
					text(name, p.text.style, p.text.box, .5, .5, `logo-name:${ci}`, p.text.key);
				});
			} else if (c.kind === "bar" && bars[ci]) {
				const b = bars[ci];
				const len = isNum(c.v) ? Math.abs(c.v) * b.unit : 0;
				const x0 = isNum(c.v) && c.v < 0 ? b.zero - len : b.zero;
				const thick = Math.min(em(fs, SPACE.swatch), h - 2 * g.pad);
				if (len > 0) marks.push({
					kind: "rect",
					role: "bar",
					key,
					rect: rectAt(x0, centre.y - thick / 2, len, thick),
					fill: state.barColor,
					stroke: {
						color: COLORS.ink,
						weight: STROKE.grid
					}
				});
				const lx = Math.max(b.zero, x0 + len) + (len > 0 ? g.pad : 0);
				text(c.text, {
					size: fs,
					align: "left"
				}, rectAt(lx, top, b.labelW, h), 0, .5, "cell", key);
			} else {
				const col = state.columns[ci];
				const align = c.kind === "number" && col.kind !== "auto" ? "right" : ci === 0 ? "left" : "center";
				text(c.text, {
					...style,
					align
				}, rectAt(x + g.pad, top, Math.max(0, w - 2 * g.pad), h), ALIGN[align], .5, "cell", key);
			}
		});
		const y = g.tops[ri] + g.heights[ri];
		const last = ri === cells.length - 1 || g.tops[ri + 1] + g.heights[ri + 1] > g.bottom + 1e-9;
		const stroke = rules === "none" ? null : rules === "dashed" ? last ? null : {
			color: COLORS.muted,
			weight: STROKE.grid,
			dash: "dash"
		} : last ? {
			color: COLORS.ink,
			weight: STROKE.axis
		} : {
			color: COLORS.hairline,
			weight: STROKE.grid
		};
		if (stroke) marks.push(line$1({
			x: ruleX,
			y
		}, {
			x: W,
			y
		}, "rule", stroke));
	});
	if (g.key) marks.push(...g.key.marks({
		x: W - g.key.width,
		y: H - g.key.height
	}));
	const set = boxTexts(boxed);
	return {
		width: W,
		height: H,
		marks: [...marks, ...set.marks],
		dropped: [...dropped, ...set.dropped]
	};
}
function renderTable(slide, state) {
	emit(tableScene(state), slide);
}
var tableComponent = {
	type: "reducto.table",
	fallback: (state) => chartFallback(state, (slide) => renderTable(slide, state))
};
// src/core/components/tornado.ts
var TornadoRow = strictObject({
	label: string(),
	/** Left-extending value (for tornado: negative or magnitude of downside; for butterfly: Series A >= 0). */
	left: number(),
	/** Right-extending value (for tornado: upside >= 0; for butterfly: Series B >= 0). */
	right: number()
});
var TornadoState = strictObject({
	widthPt: number(),
	heightPt: number(),
	/** Label font size in points; 14 by default. */
	fontSize: number().optional(),
	/** `"tornado"` = sensitivity swing around a center spine; `"butterfly"` = opposing comparison with centered labels. */
	mode: _enum(["tornado", "butterfly"]),
	/** Sort rows descending by total swing (default true for tornado, false for butterfly). */
	sortBySwing: boolean().optional(),
	/** Optional base-case label shown at the top of the zero spine (e.g. "Base EBITDA: $42M"). */
	baseLabel: string().optional(),
	/** The base case: when set, each row's left and right are outcomes, drawn as swings from it and labelled as values. */
	base: number().optional(),
	leftSeries: NamedSeries,
	rightSeries: NamedSeries,
	unitPrefix: string().optional(),
	unitSuffix: string().optional(),
	decimals: number().optional(),
	rows: array(TornadoRow),
	/** false: the datasheet runs factors along row 1; by default they run down column A. */
	transposed: boolean().optional(),
	datasheet: Datasheet.optional()
});
var DEFAULT_TORNADO = {
	widthPt: 864,
	heightPt: 392,
	mode: "tornado",
	sortBySwing: true,
	baseLabel: "Base EBITDA: $42.0M",
	leftSeries: {
		name: "Downside (-10% driver)",
		color: "#B91C1C"
	},
	rightSeries: {
		name: "Upside (+10% driver)",
		color: "#1E3A5F"
	},
	unitPrefix: "$",
	unitSuffix: "M",
	decimals: 1,
	rows: [
		{
			label: "Enterprise ASP",
			left: -8.4,
			right: 9.2
		},
		{
			label: "Net Dollar Retention",
			left: -6.8,
			right: 7.5
		},
		{
			label: "Cloud Hosting Cost",
			left: -4.2,
			right: 3.9
		},
		{
			label: "Sales Rep Ramp Time",
			left: -3.5,
			right: 2.8
		},
		{
			label: "FX (EUR / USD)",
			left: -2.1,
			right: 2.3
		},
		{
			label: "Support Headcount",
			left: -1.6,
			right: 1.4
		}
	]
};
/**
* Tornado: bars swing left and right of one spine, row names on the left, each row's swing on the right.
* Butterfly: two bar sets back to back, row names in the gutter between them.
*/
function tornadoScene(state) {
	const W = state.widthPt;
	const H = state.heightPt;
	const fs = fontSizeOf(state);
	const frame = rectAt(0, 0, W, H);
	const pad = em(fs, SPACE.pad);
	const style = { size: fs };
	const tornado = state.mode !== "butterfly";
	const fmt = (v) => fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", state.decimals);
	const base = state.base;
	const rows = state.rows.map((r) => {
		const [l, rr] = base === void 0 ? [r.left, r.right] : [r.left - base, r.right - base];
		return {
			label: r.label,
			l: Math.abs(l),
			r: Math.abs(rr)
		};
	});
	if (state.sortBySwing ?? tornado) rows.sort((a, b) => b.l + b.r - (a.l + a.r));
	const endText = (v, side) => !tornado ? fmt(v) : base !== void 0 ? fmt(base + side * v) : v === 0 ? fmt(0) : side < 0 ? fmt(-v) : `+${fmt(v)}`;
	const ends = rows.map((r) => ({
		l: measure(endText(r.l, -1), style),
		r: measure(endText(r.r, 1), style)
	}));
	const baseLabel = tornado ? state.baseLabel ?? (base === void 0 ? void 0 : fmt(base)) : void 0;
	const side = W * (1 - SPACE.plotShare) / 2;
	const bands = (plot) => {
		const b = band(rows.length, plot.top, bottom(plot));
		return rows.map((_r, i) => [b.start(i), b.start(i) + b.width]);
	};
	const gap = em(fs, SPACE.gap);
	const axisOf = (s, texts, role) => categoryAxis({
		side: s,
		texts,
		fontSize: fs,
		maxWidth: side,
		role,
		gap,
		align: s === "right" ? "far" : "near",
		slots: (p) => {
			const b = band(rows.length, p.top, bottom(p));
			return rows.map((_r, i) => b.slot(i));
		}
	});
	const names = axisOf("left", rows.map((r) => r.label), "row");
	const swing = axisOf("right", rows.map((r) => fmt(r.l + r.r)), "swing");
	const swingHead = measure("Swing", {
		...style,
		bold: true
	});
	const gutter = tornado ? 0 : Math.min(2 * side, Math.max(0, ...rows.map((r) => labelShapes(r.label, style)[0].width)) + 2 * pad);
	const spines = (plot) => [plot.left + (plot.width - gutter) / 2, plot.left + (plot.width + gutter) / 2];
	const header = (plot) => {
		const [xl, xr] = spines(plot);
		const room = [xl - pad - frame.left, (tornado ? W - swingHead.width - gap : W) - xr - pad];
		const legends = [state.leftSeries, state.rightSeries].map((s, i) => legend([{
			text: s.name,
			color: s.color,
			swatch: "square"
		}], fs, room[i]));
		return {
			legends,
			height: Math.max(...legends.map((l) => l.height), tornado ? swingHead.height : 0)
		};
	};
	const baseM = baseLabel ? fit$1(baseLabel, {
		...style,
		bold: true
	}, W) : null;
	const guides = [{
		side: "top",
		size: (plot) => header(plot).height + pad + (baseM ? baseM.height + pad : 0)
	}];
	if (tornado) guides.push(names.guide, swing.guide);
	const { plot } = dock(frame, guides, pad);
	const cx = plot.left + plot.width / 2;
	const [xl, xr] = spines(plot);
	const half = xl - plot.left;
	const k = Math.min(fitReach(rows.map((r, i) => ({
		a: r.l,
		b: ends[i].l.width + pad
	})), half), fitReach(rows.map((r, i) => ({
		a: r.r,
		b: ends[i].r.width + pad
	})), half));
	const marks = [];
	const specs = [];
	const ys = bands(plot);
	rows.forEach((r, i) => {
		const [y0, y1] = ys[i];
		const bars = [{
			key: `row:${i}:l`,
			rect: rectAt(xl - r.l * k, y0, r.l * k, y1 - y0),
			fill: state.leftSeries.color,
			text: endText(r.l, -1),
			out: "left"
		}, {
			key: `row:${i}:r`,
			rect: rectAt(xr, y0, r.r * k, y1 - y0),
			fill: state.rightSeries.color,
			text: endText(r.r, 1),
			out: "right"
		}];
		for (const b of bars) {
			marks.push({
				kind: "rect",
				role: "bar",
				key: b.key,
				rect: b.rect,
				fill: b.fill
			});
			const candidates = labelShapes(b.text, style).map((m) => beside(b.rect, m, b.out, fs, em(fs, m.rank)));
			specs.push({
				id: `value:${b.key}`,
				text: b.text,
				key: b.key,
				role: "value",
				color: COLORS.ink,
				candidates
			});
		}
		if (!tornado) {
			const c = {
				x: cx,
				y: (y0 + y1) / 2
			};
			const candidates = labelShapes(r.label, style).filter((m) => m.width + 2 * pad <= gutter).map((m) => centred(c, m, em(fs, m.rank)));
			const home = centred(c, labelShapes(r.label, style)[0]).box;
			specs.push({
				id: `row:${String(i).padStart(4, "0")}`,
				text: r.label,
				role: "row",
				color: COLORS.ink,
				candidates,
				home
			});
		}
	});
	if (tornado) specs.push(...names.specs(plot), ...swing.specs(plot));
	for (const x of /* @__PURE__ */ new Set([xl, xr])) marks.push(line$1({
		x,
		y: plot.top
	}, {
		x,
		y: bottom(plot)
	}, "spine"));
	const { legends, height } = header(plot);
	const headTop = plot.top - pad - height;
	const [ll, rl] = legends;
	marks.push(...ll.marks({
		x: xl - pad - ll.width,
		y: headTop
	}), ...rl.marks({
		x: xr + pad,
		y: headTop
	}));
	if (tornado) marks.push(textMark(swingHead, {
		x: W,
		y: headTop
	}, 1, 0, {
		color: COLORS.ink,
		bold: true,
		align: "right"
	}, "swing-head"));
	if (baseM) {
		const x = Math.max(baseM.width / 2, Math.min(W - baseM.width / 2, cx));
		marks.push(textMark(baseM, {
			x,
			y: headTop - pad
		}, .5, 1, {
			color: COLORS.ink,
			bold: true
		}, "base"));
	}
	const placement = place(specs, marks, frame, fs);
	marks.push(...labelMarks(placement));
	return {
		width: W,
		height: H,
		marks,
		dropped: placement.dropped
	};
}
function renderTornado(slide, state) {
	emit(tornadoScene(state), slide);
}
var tornadoComponent = {
	type: "reducto.tornado",
	fallback: (state) => chartFallback(state, (slide) => renderTornado(slide, state))
};
// src/core/components/index.ts
/** Every chart and element definition, headless; `src/editor/components.ts` adds the editor views. */
var CHART_COMPONENTS = [
	stackedColumnComponent,
	waterfallComponent,
	mekkoComponent,
	ganttComponent,
	tornadoComponent,
	bubbleMatrixComponent,
	sankeyComponent,
	tableComponent,
	logoWallComponent,
	agendaComponent,
	processFlowComponent,
	pieComponent,
	symbolComponent,
	connectorComponent
];
// src/core/shapes.ts
var GEOMETRY = {
	chevron: "Chevron",
	pentagon: "HomePlate",
	roundedRect: "RoundRectangle",
	rectangle: "Rectangle"
};
/** The smart-shape look: white fill, a 0.75pt black outline and 14pt black text at 90% line spacing. */
var LOOK = {
	fill: "#FFFFFF",
	ink: "#000000",
	outline: .75,
	size: 14,
	lineSpacing: .9
};
/** A rounded rectangle's corner radius: one em of its text, capped at half its short side. */
var CORNER_RADIUS = LOOK.size;
var kindOf = (s) => s.name.replace(/^cc-/, "");
/** Re-derives the tip depth or corner radius once a smart shape's size changes. */
function refreshGeometry(shape) {
	const kind = kindOf(shape);
	const short = Math.max(1, Math.min(shape.width, shape.height));
	if (kind === "chevron" || kind === "pentagon") shape.adjustments.set(0, Math.min(1, OFFICE.chevronPoint * shape.height / short));
	else if (kind === "roundedRect") shape.adjustments.set(0, Math.min(.5, CORNER_RADIUS / short));
}
/** Text insets in em: a tip shape keeps more room off its slanted edges; a text box has none. */
var INSET = {
	tip: .4,
	box: .1
};
function insetsOf(kind, size) {
	const em = kind === "chevron" || kind === "pentagon" ? INSET.tip : kind === "textBox" ? 0 : INSET.box;
	return {
		x: em * size,
		y: em * size
	};
}
/** Where PowerPoint's preset puts its text frame: a chevron loses both tips, a pentagon half its tip, a corner 29%. */
function geometryInset(shape) {
	const kind = kindOf(shape);
	const tip = OFFICE.chevronPoint * shape.height;
	if (kind === "chevron") return {
		x: 2 * tip,
		y: 0
	};
	if (kind === "pentagon") return {
		x: tip / 2,
		y: 0
	};
	if (kind !== "roundedRect") return {
		x: 0,
		y: 0
	};
	const corner = 2 * (1 - Math.SQRT1_2) * Math.min(CORNER_RADIUS, Math.min(shape.width, shape.height) / 2);
	return {
		x: corner,
		y: corner
	};
}
/** Width the text frame leaves for text. */
var textRoom = (shape, size) => Math.max(1, shape.width - geometryInset(shape).x - insetsOf(kindOf(shape), size).x);
/** Inserts a smart shape: a chevron, pentagon (home plate), rounded rectangle, rectangle or text box. */
function addSmartShape(slide, spec) {
	const box = {
		left: spec.left,
		top: spec.top,
		width: spec.width,
		height: spec.height
	};
	const boxed = spec.kind !== "textBox";
	const shape = boxed ? slide.shapes.addGeometricShape(GEOMETRY[spec.kind], box) : slide.shapes.addTextBox(spec.text ?? "", box);
	if (boxed) shape.textFrame.textRange.text = spec.text ?? "";
	shape.name = "cc-" + spec.kind;
	const fill = spec.fill ?? (boxed ? LOOK.fill : void 0);
	if (fill) shape.fill.setSolidColor(fill);
	else shape.fill.clear();
	const outline = spec.outline === void 0 ? boxed ? LOOK.ink : null : spec.outline;
	shape.lineFormat.visible = !!outline;
	if (outline) {
		shape.lineFormat.color = outline;
		shape.lineFormat.weight = LOOK.outline;
	}
	if (boxed) refreshGeometry(shape);
	const size = spec.fontSize ?? LOOK.size;
	const pad = insetsOf(spec.kind, size);
	const tf = shape.textFrame;
	Object.assign(tf, {
		leftMargin: pad.x,
		rightMargin: 0,
		topMargin: pad.y,
		bottomMargin: pad.y
	});
	tf.wordWrap = true;
	tf.verticalAlignment = "Middle";
	tf.textRange.paragraphFormat.horizontalAlignment = spec.align ?? "Center";
	tf.textRange.paragraphFormat.lineSpacing = LOOK.lineSpacing;
	Object.assign(tf.textRange.font, {
		name: THEME_FONT,
		size,
		bold: spec.bold ?? false,
		color: spec.textColor ?? LOOK.ink
	});
	if (spec.locked?.length) shape.tags.add("CHART_LOCK", spec.locked.join(","));
	return shape;
}
/** A process: one chevron (or a leading pentagon then chevrons) per step, side by side, each overlapping the last. */
function addProcessArrows(slide, steps, box, opts = {}) {
	const n = Math.max(1, steps.length);
	const gap = opts.gap ?? 4;
	const w = (box.width - gap * (n - 1)) / n;
	return steps.map((text, i) => addSmartShape(slide, {
		kind: i === 0 && opts.first === "pentagon" ? "pentagon" : "chevron",
		text,
		fill: opts.fill,
		left: box.left + i * (w + gap),
		top: box.top,
		width: w,
		height: box.height
	}));
}
var lockedEdges = (s) => new Set((s.tags.items.find((t) => t.key === "CHART_LOCK")?.value ?? "").split(","));
/** Aligns shapes on the first one's edge. */
function alignShapes(shapes, edge, to = shapes[0]) {
	for (const s of shapes) {
		if (s === to) continue;
		if (edge === "left") s.left = to.left;
		if (edge === "right") s.left = to.left + to.width - s.width;
		if (edge === "center") s.left = to.left + (to.width - s.width) / 2;
		if (edge === "top") s.top = to.top;
		if (edge === "bottom") s.top = to.top + to.height - s.height;
		if (edge === "middle") s.top = to.top + (to.height - s.height) / 2;
	}
}
/** Spreads shapes so the gaps between them are equal, keeping the outermost two in place. */
function distributeShapes(shapes, axis) {
	const h = axis === "horizontal";
	const pos = (s) => h ? s.left : s.top;
	const len = (s) => h ? s.width : s.height;
	const sorted = [...shapes].sort((a, b) => pos(a) - pos(b));
	if (sorted.length < 3) return;
	const first = sorted[0];
	const last = sorted[sorted.length - 1];
	const total = sorted.reduce((a, s) => a + len(s), 0);
	const gap = (pos(last) + len(last) - pos(first) - total) / (sorted.length - 1);
	let at = pos(first) + len(first) + gap;
	for (const s of sorted.slice(1, -1)) {
		if (h) s.left = at;
		else s.top = at;
		at += len(s) + gap;
	}
}
/** Gives shapes the same width, height or both: the largest. */
function sameSize(shapes, dim) {
	const w = Math.max(...shapes.map((s) => s.width));
	const hgt = Math.max(...shapes.map((s) => s.height));
	for (const s of shapes) {
		const locked = lockedEdges(s);
		if (dim !== "height" && !(locked.has("left") && locked.has("right"))) {
			if (locked.has("right")) s.left -= w - s.width;
			s.width = w;
		}
		if (dim !== "width" && !(locked.has("top") && locked.has("bottom"))) {
			if (locked.has("bottom")) s.top -= hgt - s.height;
			s.height = hgt;
		}
	}
}
/** Swaps two shapes' places (Swap), each keeping its size, anchored at the other's top-left. */
function swapShapes(a, b) {
	const [al, at] = [a.left, a.top];
	a.left = b.left;
	a.top = b.top;
	b.left = al;
	b.top = at;
}
/** Groups shapes into one (Group); returns the group shape. */
function groupShapes(slide, shapes) {
	return slide.shapes.addGroup(shapes);
}
/** Dissolves a group back into its members. */
function ungroupShape(group) {
	group.group.ungroup();
}
/** Turns a shape to an angle in degrees, clockwise. */
function rotateShape(shape, degrees) {
	shape.rotation = (degrees % 360 + 360) % 360;
}
/** Mirrors a shape. */
function flipShape(shape, axis) {
	shape.flip(axis === "horizontal" ? "Horizontal" : "Vertical");
}
/** Brings a shape to the front or sends it to the back. */
function orderShape(shape, to) {
	shape.setZOrder({
		front: "BringToFront",
		back: "SendToBack",
		forward: "BringForward",
		backward: "SendBackward"
	}[to]);
}
/** Lines `text` wraps to in width `w`; Infinity when a word does not fit. */
function lineCount(text, size, w) {
	const m = measure(text, { size }, w);
	return m.width > w ? 1e400 : m.lines.length;
}
/** The largest size, up to `max`, at which a shape's text fits its box. */
function fittingFontSize(shape, max = 14, min = 6) {
	const text = shape.textFrame.textRange.text;
	for (let size = max; size > min; size -= .5) {
		const room = shape.height - 2 * insetsOf(kindOf(shape), size).y - geometryInset(shape).y;
		if (lineCount(text, size, textRoom(shape, size)) * lineHeight(size) * LOOK.lineSpacing <= room) return size;
	}
	return min;
}
/** Shared font size: every shape gets the largest size at which all their texts still fit. */
function sameFontSize(shapes, max = 14) {
	const size = Math.min(...shapes.map((s) => fittingFontSize(s, max)));
	for (const s of shapes) s.textFrame.textRange.font.size = size;
	return size;
}
/** Pixel size of a PNG, JPEG or GIF; null when unknown. */
function imageSize(bytes) {
	const u32 = (i) => (bytes[i] << 24 | bytes[i + 1] << 16 | bytes[i + 2] << 8 | bytes[i + 3]) >>> 0;
	if (bytes[0] === 137 && bytes[1] === 80) return {
		width: u32(16),
		height: u32(20)
	};
	if (bytes[0] === 71 && bytes[1] === 73) return {
		width: bytes[6] | bytes[7] << 8,
		height: bytes[8] | bytes[9] << 8
	};
	if (bytes[0] === 255 && bytes[1] === 216) for (let i = 2; i + 9 < bytes.length;) {
		if (bytes[i] !== 255) return null;
		const marker = bytes[i + 1];
		const len = bytes[i + 2] << 8 | bytes[i + 3];
		if (marker >= 192 && marker <= 207 && ![
			196,
			200,
			204
		].includes(marker)) return {
			height: bytes[i + 5] << 8 | bytes[i + 6],
			width: bytes[i + 7] << 8 | bytes[i + 8]
		};
		i += 2 + len;
	}
	return null;
}
/** Image placeholder: puts a picture in a box, cropped to fill it or fitted inside it. */
function addImage(slide, bytes, opts) {
	const box = {
		left: opts.left,
		top: opts.top,
		width: opts.width,
		height: opts.height
	};
	const mode = opts.mode ?? "fill";
	const size = imageSize(bytes);
	if (mode === "fit" && size) {
		const k = Math.min(box.width / size.width, box.height / size.height);
		const w = size.width * k;
		const h = size.height * k;
		const f = opts.align === "start" ? 0 : opts.align === "end" ? 1 : .5;
		return slide.shapes.addPicture(bytes, {
			left: box.left + (box.width - w) * f,
			top: box.top + (box.height - h) * f,
			width: w,
			height: h
		});
	}
	const pic = slide.shapes.addPicture(bytes, box);
	if (mode === "fill" && size) pic.pictureFormat.cropToFill();
	return pic;
}
/** Recolours an SVG icon: every fill and stroke but "none" takes `color`. */
function recolorSvg(svg, color) {
	const painted = svg.replace(/(fill|stroke)="(?!none)[^"]*"/g, `$1="${color}"`).replace(/(fill|stroke):\s*(?!none)[^;"]+/g, `$1:${color}`);
	return /<svg[^>]*\sfill=/.test(painted) ? painted : painted.replace(/<svg\b/, `<svg fill="${color}"`);
}
/** Inserts an SVG icon, recoloured, as a picture. */
function addIcon(slide, svg, opts) {
	const text = opts.color ? recolorSvg(svg, opts.color) : svg;
	const pic = slide.shapes.addPicture(new TextEncoder().encode(text), {
		left: opts.left,
		top: opts.top,
		width: opts.width,
		height: opts.height
	});
	pic.name = "cc-icon";
	return pic;
}
/**
* Automatic sizing: the shape grows to fit its text on its unlocked edges only. Width grows first when
* top and bottom are both locked; otherwise the height grows about its middle, down from a locked top or up from a
* locked bottom. A tip or corner keeps its look at the new size.
*/
function fitToText(shape) {
	const locked = lockedEdges(shape);
	const text = shape.textFrame.textRange.text;
	const size = shape.textFrame.textRange.font.size ?? LOOK.size;
	const pad = insetsOf(kindOf(shape), size);
	if (locked.has("top") && locked.has("bottom")) {
		if (locked.has("left") && locked.has("right")) return;
		const need = Math.max(...text.split(/\r|\n/).map((l) => lineWidth(l, { size })));
		const width = shape.width + need - textRoom(shape, size);
		if (width <= shape.width) return;
		if (locked.has("right")) shape.left -= width - shape.width;
		shape.width = width;
		refreshGeometry(shape);
		return;
	}
	const lines = lineCount(text, size, textRoom(shape, size));
	if (!Number.isFinite(lines)) return;
	const height = lines * lineHeight(size) * LOOK.lineSpacing + 2 * pad.y + geometryInset(shape).y;
	const grow = height - shape.height;
	if (locked.has("bottom") && !locked.has("top")) shape.top -= grow;
	else if (!locked.has("top")) shape.top -= grow / 2;
	shape.height = height;
	refreshGeometry(shape);
}
// src/core/analytics.ts
/** Geometry shared by analytical charts. All sizes are in slide points. */
var Size = strictObject({
	widthPt: number().positive(),
	heightPt: number().positive(),
	fontSize: number().positive().optional(),
	unitPrefix: string().optional(),
	unitSuffix: string().optional(),
	decimals: number().int().min(0).max(10).optional(),
	colors: array(string()).min(1).optional()
});
var Row = strictObject({
	label: string().trim().min(1),
	values: array(number()).min(1),
	color: string().optional()
});
var Matrix = Size.extend({
	columns: array(string().min(1)).min(1),
	rows: array(Row).min(1)
});
var Item = strictObject({
	label: string().trim().min(1),
	value: number().nonnegative(),
	color: string().optional()
});
var HeatmapState = Matrix.extend({ domain: tuple([number(), number()]).optional() });
var BumpState = Matrix.extend({ ascending: boolean().optional() });
var SmallMultiplesState = Matrix.extend({
	across: number().int().positive().optional(),
	mark: _enum(["line", "bar"]).optional()
});
var BoxPlotState = Size.extend({ rows: array(Row).min(1) });
var FunnelState = Size.extend({ items: array(Item).min(1) });
var TreemapState = Size.extend({ items: array(Item).min(1) });
function canvas(s) {
	const { widthPt: w, heightPt: h } = s, fs = fontSizeOf(s), pad = em(fs, SPACE.pad);
	const scene = {
		width: w,
		height: h,
		marks: [],
		dropped: []
	};
	const marks = scene.marks;
	const colors = s.colors ?? PALETTES.emerald.series;
	const color = (i) => colors[i % colors.length];
	const fmt = (v) => fmtVal(v, s.unitPrefix, s.unitSuffix, s.decimals);
	function label(value, box, role, fill = COLORS.ink, bold = false, align = "center", key) {
		const m = fit$1(value, {
			size: fs,
			bold
		}, box.width, 2, box.height);
		if (!m) {
			scene.dropped.push({
				text: value,
				box,
				reason: "Label does not fit its cell"
			});
			return;
		}
		const a = align === "left" ? 0 : align === "right" ? 1 : .5;
		marks.push(textMark(m, {
			x: box.left + box.width * a,
			y: centre(box).y
		}, a, .5, {
			color: fill,
			bold,
			align
		}, role, key));
	}
	const block = (rect, fill, role, key) => marks.push({
		kind: "rect",
		rect,
		fill,
		role,
		key,
		stroke: {
			color: COLORS.paper,
			weight: STROKE.axis
		}
	});
	const dot = (at, fill, key) => marks.push({
		kind: "disc",
		disc: {
			...at,
			r: fs * SPACE.pad
		},
		fill,
		role: "point",
		key
	});
	const gutter = (names) => Math.min(w / 3, Math.max(...names.map((n) => measure(n, { size: fs }).width)) + 2 * pad);
	return {
		scene,
		marks,
		w,
		h,
		fs,
		pad,
		color,
		fmt,
		label,
		block,
		dot,
		gutter
	};
}
var ink = (fill) => isDark(fill) ? COLORS.onDark : COLORS.ink;
var extent = (rows) => {
	let lo = 1e400, hi = -1e400;
	for (const row of rows) for (const v of row.values) {
		lo = Math.min(lo, v);
		hi = Math.max(hi, v);
	}
	return [lo, hi];
};
function heatmapScene(s) {
	const { scene, w, h, pad, fmt, label, block, gutter } = canvas(s);
	const [lo, hi] = s.domain ?? extent(s.rows);
	const colors = s.colors ?? [COLORS.shade, ...PALETTES.emerald.series.slice().reverse()];
	const left = gutter(s.rows.map((r) => r.label)), cw = (w - left) / s.columns.length, rh = h / (s.rows.length + 1);
	s.columns.forEach((v, i) => label(v, rectAt(left + i * cw, 0, cw, rh), "column", COLORS.ink, true));
	s.rows.forEach((r, i) => {
		const y = (i + 1) * rh;
		label(r.label, rectAt(0, y, left - pad, rh), "row", COLORS.ink, false, "left");
		r.values.forEach((v, j) => {
			const t = hi === lo ? .5 : (v - lo) / (hi - lo);
			const fill = colors[Math.max(0, Math.min(colors.length - 1, Math.floor(t * colors.length)))];
			const box = rectAt(left + j * cw, y, cw, rh);
			block(box, fill, "cell", r.label);
			label(fmt(v), box, "value", ink(fill), false, "center", r.label);
		});
	});
	return scene;
}
function bumpScene(s) {
	const { scene, marks, w, h, pad, label, gutter, color, dot } = canvas(s);
	const side = Math.max(gutter(s.rows.map((r) => r.label)), Math.min(w / 3, gutter(s.columns) / 2));
	const step = (w - 2 * side) / (s.columns.length - 1), rh = h / (s.rows.length + 1);
	const positions = s.rows.map(() => []);
	s.columns.forEach((name, j) => {
		const x = side + j * step;
		const span = Math.min(step, 2 * side);
		label(name, rectAt(x - span / 2, 0, span, rh), "period", COLORS.ink, true);
		s.rows.map((r, i) => ({
			v: r.values[j],
			i
		})).sort((a, b) => s.ascending ? a.v - b.v : b.v - a.v).forEach(({ i }, rank) => positions[i].push({
			x,
			y: (rank + 1.5) * rh
		}));
	});
	positions.forEach((points, i) => {
		const row = s.rows[i], fill = row.color ?? color(i);
		marks.push({
			kind: "path",
			points,
			role: "rank",
			key: row.label,
			stroke: {
				color: fill,
				weight: STROKE.series
			}
		});
		const first = points[0], last = points.at(-1);
		label(row.label, rectAt(0, first.y - rh / 2, side - 2 * pad, rh), "start", COLORS.ink, false, "right");
		label(row.label, rectAt(w - side + 2 * pad, last.y - rh / 2, side - 2 * pad, rh), "end", COLORS.ink, false, "left");
	});
	positions.forEach((ps, i) => ps.forEach((p) => dot(p, s.rows[i].color ?? color(i), s.rows[i].label)));
	return scene;
}
function boxStats(values) {
	if (!values.length || values.some((x) => !Number.isFinite(x))) throw new Error("Expected finite observations");
	const sorted = [...values].sort((a, b) => a - b);
	const q = (p) => {
		const t = (sorted.length - 1) * p, k = Math.floor(t);
		return sorted[k] + (sorted[Math.ceil(t)] - sorted[k]) * (t - k);
	};
	const q1 = q(.25), median = q(.5), q3 = q(.75), fence = 1.5 * (q3 - q1);
	const inside = sorted.filter((v) => v >= q1 - fence && v <= q3 + fence);
	const low = inside[0], high = inside.at(-1);
	return {
		q1,
		median,
		q3,
		low,
		high,
		outliers: sorted.filter((v) => v < low || v > high)
	};
}
function boxPlotScene(s) {
	const { scene, w, h, fs, marks, pad, fmt, label, color, block, gutter } = canvas(s);
	const [lo, hi] = extent(s.rows), left = gutter(s.rows.map((r) => r.label));
	const axis = fitTicks((k) => linear(lo, hi === lo ? hi + 1 : hi, k), w - left, (d) => Math.max(0, ...d.ticks.map((v) => measure(fmt(v), { size: fs }).width)), fs);
	const margin = Math.min(w / 6, Math.max(0, ...axis.ticks.map((v) => measure(fmt(v), { size: fs }).width)) / 2 + pad);
	const x = scale(axis, left + margin, w - margin).map, base = h - 2 * fs, rh = base / s.rows.length;
	if (rh <= 0) throw new Error("Box plot needs more height");
	for (const v of axis.ticks) {
		marks.push(line$1({
			x: x(v),
			y: 0
		}, {
			x: x(v),
			y: base
		}, "grid", {
			color: COLORS.grid,
			weight: STROKE.grid
		}));
		label(fmt(v), rectAt(x(v) - margin, base, 2 * margin, h - base), "tick");
	}
	s.rows.forEach((row, i) => {
		const y = rh * (i + .5), half = rh / 4, fill = row.color ?? color(i);
		const { low, high, median, q1, q3, outliers } = boxStats(row.values);
		label(row.label, rectAt(0, i * rh, left - pad, rh), "row", COLORS.ink, false, "left");
		marks.push(line$1({
			x: x(low),
			y
		}, {
			x: x(high),
			y
		}, "whisker"));
		for (const v of [low, high]) marks.push(line$1({
			x: x(v),
			y: y - half / 2
		}, {
			x: x(v),
			y: y + half / 2
		}, "cap"));
		if (q3 > q1) block(rectAt(x(q1), y - half, x(q3) - x(q1), 2 * half), fill, "quartiles", row.label);
		marks.push(line$1({
			x: x(median),
			y: y - half
		}, {
			x: x(median),
			y: y + half
		}, "median", {
			color: q1 === q3 ? COLORS.ink : ink(fill),
			weight: STROKE.series
		}));
		for (const v of outliers) marks.push({
			kind: "disc",
			role: "outlier",
			disc: {
				x: x(v),
				y,
				r: pad
			},
			fill: COLORS.ink
		});
	});
	return scene;
}
function funnelScene(s) {
	const { scene, w, h, label, fmt, block, pad, gutter, color } = canvas(s);
	const peak = s.items.reduce((v, item) => Math.max(v, item.value), 0);
	const left = gutter(s.items.map((r) => r.label)), end = gutter(s.items.map((r) => fmt(r.value)));
	const rh = h / s.items.length;
	s.items.forEach(({ label: name, value, color: fill }, i) => {
		const width = (w - left - end) * value / peak, y = i * rh;
		if (width > 0) block(rectAt(left + (w - left - end - width) / 2, y, width, rh), fill ?? color(i), "stage", name);
		label(name, rectAt(0, y, left - pad, rh), "stage-label", COLORS.ink, false, "left");
		label(fmt(value), rectAt(w - end + pad, y, end - pad, rh), "value", COLORS.ink, false, "right");
	});
	return scene;
}
function treemapScene(s) {
	const { scene, w, h, label, fmt, block, color, pad } = canvas(s);
	function tile(items, box) {
		if (items.length === 1) {
			const item = items[0], fill = item.color;
			block(box, fill, "tile", item.label);
			const gap = Math.min(pad, box.width / 2, box.height / 2);
			label(item.label + "\n" + fmt(item.value), rectAt(box.left + gap, box.top + gap, box.width - 2 * gap, box.height - 2 * gap), "tile-label", ink(fill), true, "center", item.label);
			return;
		}
		const total = items.reduce((sum, i) => sum + i.value, 0);
		let k = 1, part = items[0].value;
		while (k < items.length - 1 && Math.abs(total / 2 - part - items[k].value) < Math.abs(total / 2 - part)) part += items[k++].value;
		const { width, height, left, top } = box;
		const vertical = width >= height, cut = (vertical ? width : height) * part / total;
		tile(items.slice(0, k), rectAt(left, top, vertical ? cut : width, vertical ? height : cut));
		tile(items.slice(k), vertical ? rectAt(left + cut, top, width - cut, height) : rectAt(left, top + cut, width, height - cut));
	}
	tile(s.items.map((v, i) => ({
		...v,
		color: v.color ?? color(i)
	})).filter((v) => v.value > 0).sort((a, b) => b.value - a.value), rectAt(0, 0, w, h));
	return scene;
}
function smallMultiplesScene(s) {
	const { scene, marks, w, h, fs, pad, label, fmt, color, dot, block } = canvas(s);
	const [min, max] = extent(s.rows);
	const lo = Math.min(0, min), hi = min === 0 && max === 0 ? 1 : Math.max(0, max);
	const n = Math.min(s.rows.length, s.across ?? Math.ceil(Math.sqrt(s.rows.length)));
	const pw = w / n, ph = h / Math.ceil(s.rows.length / n), head = lineHeight(fs) + 2 * pad;
	if (ph <= 3 * head || pw <= 4 * fs) throw new Error("Small multiples need more space per panel");
	const gutter = Math.min(pw / 3, Math.max(...[lo, hi].map((v) => measure(fmt(v), { size: fs }).width)) + 2 * pad);
	s.rows.forEach((row, i) => {
		const left = i % n * pw, top = Math.floor(i / n) * ph, fill = row.color ?? color(0);
		const y = scale(linear(lo, hi, 2, {
			min: lo,
			max: hi
		}), top + ph - head - fs / 2, top + head + fs / 2).map;
		const cw = (pw - gutter - fs) / s.columns.length;
		label(row.label, rectAt(left, top, pw, head), "panel-title", COLORS.ink, true);
		for (const v of /* @__PURE__ */ new Set([
			lo,
			hi,
			0
		])) {
			marks.push(line$1({
				x: left + gutter,
				y: y(v)
			}, {
				x: left + pw - fs,
				y: y(v)
			}, "grid", {
				color: COLORS.hairline,
				weight: STROKE.axis
			}));
			if (v !== 0 || v === lo || v === hi || Math.min(y(lo) - y(0), y(0) - y(hi)) >= head) label(fmt(v), rectAt(left, y(v) - head / 2, gutter - pad, head), "tick", COLORS.ink, false, "right");
		}
		const points = row.values.map((v, j) => {
			const x = left + gutter + (j + .5) * cw;
			label(s.columns[j], rectAt(x - cw / 2, top + ph - head, cw, head), "category");
			if (s.mark === "bar" && v !== 0) block(rectAt(x - cw / 4, Math.min(y(v), y(0)), cw / 2, Math.abs(y(v) - y(0))), fill, "bar", row.label);
			return {
				x,
				y: y(v)
			};
		});
		if (s.mark !== "bar") {
			if (points.length > 1) marks.push({
				kind: "path",
				role: "panel-line",
				key: row.label,
				points,
				stroke: {
					color: fill,
					weight: STROKE.series
				}
			});
			points.forEach((p) => dot(p, fill, row.label));
		}
	});
	return scene;
}
// src/core/spec.ts
/** A kind's spec: its state's fields, all optional, with the common ones. */
var spec = (kind, state) => strictObject({
	kind: literal(kind),
	state: state.extend(ChartCommon.shape)
});
/** A kind's state in a spec: every field optional but its data lists, each with at least its count of entries. */
function filled(state, least) {
	const lists = Object.entries(least).map(([f, n]) => [f, state.shape[f].min(n)]);
	return state.partial().extend(Object.fromEntries(lists));
}
/** Discriminated union of all chart specs accepted by the programmatic agent API. */
var ChartSpec = discriminatedUnion("kind", [
	spec("stackedColumn", filled(StackedColumnState, {
		series: 1,
		columns: 1
	})),
	spec("waterfall", filled(WaterfallState, {
		series: 1,
		columns: 2
	})),
	spec("mekko", filled(MekkoState, {
		series: 1,
		columns: 1
	})),
	spec("gantt", filled(GanttState, { rows: 1 })),
	spec("tornado", filled(TornadoState, { rows: 1 })),
	spec("bubble", filled(BubbleMatrixState, { points: 1 })),
	spec("sankey", filled(SankeyState, { links: 1 })),
	spec("table", filled(TableState, {
		columns: 1,
		rows: 1
	})),
	spec("logoWall", filled(LogoWallState, { groups: 1 })),
	spec("agenda", filled(AgendaState, { chapters: 1 })),
	spec("processFlow", filled(ProcessFlowState, { steps: 1 })),
	spec("pie", filled(PieState, { slices: 1 })),
	spec("heatmap", filled(HeatmapState, {
		rows: 1,
		columns: 1
	})),
	spec("bump", filled(BumpState, {
		rows: 1,
		columns: 2
	})),
	spec("smallMultiples", filled(SmallMultiplesState, {
		rows: 1,
		columns: 1
	})),
	spec("boxPlot", filled(BoxPlotState, { rows: 1 })),
	spec("funnel", filled(FunnelState, { items: 1 })),
	spec("treemap", filled(TreemapState, { items: 1 })),
	spec("symbol", SymbolState.partial().required({ kind: true }))
]);
/** Every chart kind, in the order of the union. */
var SPEC_KINDS = ChartSpec.options.map((o) => o.shape.kind.value);
/** The JSON Schema of a chart spec, for agents that write specs as JSON. */
var chartSpecJsonSchema = () => toJSONSchema(ChartSpec);
// src/core/validate.ts
var failed = (found) => found.filter((f) => f !== true);
var list = (xs) => xs.map((x) => JSON.stringify(x)).join(", ");
var show = (v) => typeof v === "number" ? String(v) : JSON.stringify(v);
var isObj = (v) => typeof v === "object" && v !== null && !Array.isArray(v);
/** Edit distance, one row at a time. */
function distance(a, b) {
	let row = Array.from({ length: b.length + 1 }, (_, j) => j);
	for (let i = 1; i <= a.length; i++) {
		const next = [i];
		for (let j = 1; j <= b.length; j++) next[j] = Math.min(row[j] + 1, next[j - 1] + 1, row[j - 1] + Number(a[i - 1] !== b[j - 1]));
		row = next;
	}
	return row[b.length];
}
/** The closest allowed name, as a hint after an unknown one. */
function didYouMean(name, allowed) {
	const best = allowed.map((a) => ({
		a,
		d: distance(name.toLowerCase(), String(a).toLowerCase())
	})).sort((x, y) => x.d - y.d)[0];
	return best && best.d <= Math.max(2, Math.floor(name.length / 3)) ? ` Did you mean "${String(best.a)}"?` : "";
}
/** A value outside a closed list: the list and the closest entry. */
var useOneOf = (value, allowed) => `use one of ${list(allowed)}.${didYouMean(String(value), allowed)}`;
var notOneOf = (value, allowed) => `is ${show(value)}; ${useOneOf(value, allowed)}`;
function unionTail(iss) {
	const inst = iss.inst;
	const key = inst?._zod.def.discriminator;
	if (key && isObj(iss.input)) {
		const values = inst._zod.def.options.flatMap((o) => [...o._zod.propValues?.[key] ?? []]);
		const value = iss.input[key];
		return value === void 0 ? `is required; use one of ${list(values)}.` : notOneOf(value, values);
	}
	const flat = iss.errors.map((branch) => branch.length === 1 ? branch[0] : void 0);
	if (flat.some((b) => !b || b.path.length)) return `is ${show(iss.input)}, which matches none of its forms.`;
	const forms = flat.map((b) => b.code === "invalid_value" ? list(b.values) : b.code === "invalid_type" ? b.expected : "");
	return `is ${show(iss.input)}; use ${forms.join(" or ")}.`;
}
function tail(iss) {
	switch (iss.code) {
		case "unrecognized_keys": {
			const allowed = Object.keys(iss.inst?._zod.def.shape ?? {});
			return iss.keys.map((k) => `has no field "${k}".${didYouMean(k, allowed)}`).join("\n");
		}
		case "invalid_value": return notOneOf(iss.input, iss.values);
		case "invalid_type": return iss.input === void 0 ? "is required." : `must be ${iss.expected === "number" ? "a finite number" : `of type ${iss.expected}`}, not ${show(iss.input)}.`;
		case "too_small":
			if (iss.origin === "array") return `needs at least ${iss.minimum} ${iss.minimum === 1 ? "entry" : "entries"}.`;
			return `must be ${iss.inclusive ? ">=" : ">"} ${iss.minimum}, not ${show(iss.input)}.`;
		case "too_big": return `must be ${iss.inclusive ? "<=" : "<"} ${iss.maximum}, not ${show(iss.input)}.`;
		case "invalid_format": return "must not be blank.";
		case "invalid_union": return unionTail(iss);
	}
}
/** The kind and a field path, naming a list entry by its name or label where it has one. */
function where(kind, path, state) {
	let at = state;
	let out = kind;
	for (const seg of path) {
		const item = at?.[seg];
		const named = isObj(item) && (item.name ?? item.label ?? item.task ?? item.title ?? item.header);
		if (typeof seg !== "number") out += ` ${String(seg)}`;
		else out += typeof named === "string" && named ? ` ${JSON.stringify(named)}` : `[${seg}]`;
		at = item;
	}
	return out;
}
function schemaErrors(spec) {
	const res = ChartSpec.safeParse(spec, { error: tail });
	if (res.success) return [];
	return res.error.issues.toSorted((a, b) => Number(b.code === "unrecognized_keys") - Number(a.code === "unrecognized_keys")).flatMap((iss) => iss.message.split("\n").map((m) => `${where(spec.kind, iss.path.slice(1), spec.state)} ${m}`));
}
/** A name that must match one of a list, such as an arrow's category. */
var ref = (at, name, have) => [name === void 0 || have.includes(name) || `${at} ${show(name)} is not one of ${list(have)}.${didYouMean(String(name), have)}`];
/** An arrow's two ends, each a category of the chart. */
var ends = (at, a, labels) => [...ref(`${at}.from`, a.from, labels), ...ref(`${at}.to`, a.to, labels)];
var unique = (names) => new Set(names).size === names.length;
/** Each label override names a category, and a series of the chart (or "total" where totals exist). */
var labelRefs = (kind, labels = [], series, cats) => labels.flatMap((o, i) => [...ref(`${kind} labels[${i}].category`, o.category, cats), ...ref(`${kind} labels[${i}].series`, o.series, series)]);
var breakOk = (kind, brk) => [!brk || brk.from >= 0 && brk.to > brk.from || `${kind} valueBreak needs 0 <= from < to.`];
/** Series and their category columns: unique names, one value per series. */
function seriesColumns(kind, series, cols) {
	return [unique(series.map((s) => s.name)) || `${kind} series names must be unique.`, ...cols.map(({ label, values }) => {
		const n = values?.length ?? series.length;
		return n === series.length || `${kind} column "${label}" has ${n} values for ${series.length} series.`;
	})];
}
function dupLabels(kind, columns) {
	const labels = columns.map((c) => c.label);
	return [...new Set(labels.filter((l, i) => labels.indexOf(l) !== i))].map((l) => `${kind} category "${l}" appears twice; arrows find only the first.`);
}
var SPREAD_HINT = "A spread DEFAULT_* sample brings its own arrows: set cagrArrows and diffArrows to [] or to your categories.";
var dateOk = (d) => typeof d === "string" && !Number.isNaN(Date.parse(d));
/** Two dates in order, `b` after `a` (or on it, with `same`); not checked where either is no date. */
function inOrder(a, b, same = false) {
	if (!dateOk(a) || !dateOk(b)) return true;
	const d = Date.parse(b) - Date.parse(a);
	return d > 0 || same && d === 0;
}
/** An optional date field: absent, or a date `Date.parse` reads. */
var date = (at, d) => [d === void 0 || dateOk(d) || `${at} "${d}" is not a date.`];
function ganttItem(r, at, task) {
	const { start, end } = r;
	return [
		r.kind === "none" || dateOk(start) || `Invalid start date "${start}" on task "${task}".`,
		end === void 0 || dateOk(end) || `Invalid end date "${end}" on task "${task}".`,
		inOrder(start, end, true) || `${at} ends before it starts.`
	];
}
function ganttToday({ rangeStart: start, rangeEnd: end, today }) {
	if (!dateOk(today) || !dateOk(start) || !dateOk(end)) return [];
	const t = Date.parse(today);
	return [t >= Date.parse(start) && t <= Date.parse(end) || `gantt today "${today}" is outside the range, so no today line is drawn.`];
}
function matrixChecks(st) {
	return st.rows.map((r) => r.values.length === st.columns.length || "Expected one value per column in " + r.label);
}
/** Each kind's rules. */
var CHECKS = {
	stackedColumn(st) {
		const labels = st.columns.map((c) => c.label);
		const names = st.series.map((s) => s.name);
		const arrow = (at, a) => [...ends(`stackedColumn ${at}`, a, labels), ...ref(`stackedColumn ${at}.series`, a.series, names)];
		const arrows = failed([...(st.cagrArrows ?? []).flatMap((a, i) => arrow(`cagrArrows[${i}]`, a)), ...(st.diffArrows ?? []).flatMap((a, i) => arrow(`diffArrows[${i}]`, a))]);
		return [
			...seriesColumns("stackedColumn", st.series, st.columns),
			!st.dateAxis || (!st.categoryOrder || st.categoryOrder === "sheet") && !st.area && st.orientation !== "bar" && st.series.every((s) => s.type === "line") && labels.length >= 2 && labels.every((l, i) => Number.isFinite(parseDay(l)) && dayIso(parseDay(l)) === l && (!i || l > labels[i - 1])) || "dateAxis requires a vertical line chart with at least two strictly increasing YYYY-MM-DD dates.",
			...(st.averageLines ?? []).flatMap((a) => [
				!a.weightBy || st.columns.every((c) => (c.values[names.indexOf(a.weightBy)] ?? 0) >= 0) && st.columns.some((c) => (c.values[names.indexOf(a.weightBy)] ?? 0) > 0),
				a.series ? names.includes(a.series) : st.series.some((s) => !s.type || s.type === "column"),
				!a.weightBy || names.includes(a.weightBy)
			].every(Boolean) ? [] : ["An average needs a known series (or column totals) and valid weights."]),
			...breakOk("stackedColumn", st.valueBreak),
			st.secondaryAxisMin === void 0 || st.secondaryAxisMax === void 0 || st.secondaryAxisMin < st.secondaryAxisMax || "stackedColumn secondaryAxisMin must be below secondaryAxisMax.",
			...arrows,
			...arrows.length ? [SPREAD_HINT] : [],
			...(st.errorBars ?? []).filter((b) => ![b.from, b.to].every((n) => names.includes(n))).map((b) => `stackedColumn errorBars ${b.from}→${b.to} must name two series.`),
			...(st.categoryBreaks ?? []).flatMap((b) => ref("stackedColumn categoryBreaks", b, labels)),
			...labelRefs("stackedColumn", st.labels, [...names, "total"], labels)
		];
	},
	waterfall(st) {
		const labels = st.columns.map((c) => c.label);
		const names = st.series.map((s) => s.name);
		const steps = st.columns.flatMap((c) => c.kind === "step" ? [c] : []);
		return [
			...seriesColumns("waterfall", st.series, steps),
			!st.reverseRows || st.orientation === "bar" || "reverseRows requires horizontal bars.",
			...breakOk("waterfall", st.valueBreak),
			st.orientation !== "bar" || !(st.cagrArrows?.length || st.valueBreak || st.categoryBreaks?.length || st.seriesLabels || st.labels?.length) || "Horizontal waterfalls support difference arrows and reference lines. Use vertical columns for CAGR, axis breaks and label overrides.",
			...(st.arrows ?? []).flatMap((a, i) => ends(`waterfall arrows[${i}]`, a, labels)),
			...(st.cagrArrows ?? []).flatMap((a, i) => ends(`waterfall cagrArrows[${i}]`, a, labels)),
			...labelRefs("waterfall", st.labels, names, labels)
		];
	},
	mekko(st) {
		const o = st.other;
		const n = st.columns.length;
		const names = st.series.map((s) => s.name);
		return [
			...seriesColumns("mekko", st.series, st.columns),
			st.axis === "unit" || !(st.axisMax || st.average) || "Mekko averages and axisMax require a unit axis.",
			...(o?.series ?? []).flatMap((s) => ref("mekko other series", s, names)),
			...(o?.columns ?? []).filter((c) => !Number.isInteger(c) || c < 0 || c >= n).map((c) => `mekko other column ${c} is not a column index (0 to ${n - 1}).`),
			!o || Boolean(o.series?.length) || o.cutoff !== void 0 || "mekko other needs series to move or a cutoff."
		];
	},
	gantt(st) {
		const { rangeStart: start, rangeEnd: end } = st;
		const tasks = st.rows.map((r) => r.task);
		const at = (t) => tasks.indexOf(t);
		const bracket = (b, i) => [
			...ends(`gantt ownerBrackets[${i}]`, b, tasks),
			at(b.to) >= at(b.from) || `gantt ownerBrackets[${i}]: its upper row ("${b.from}") comes after its lower row ("${b.to}").`,
			!st.rows.some((r, k) => r.separator && k >= at(b.from) && k < at(b.to)) || `gantt ownerBrackets[${i}] crosses a separator, which stops a label span.`
		];
		return [
			...st.rows.flatMap((r, i) => {
				const row = `gantt row "${r.task || i}"`;
				const items = (r.items ?? []).flatMap((it, j) => ganttItem(it, `${row} items[${j}]`, r.task));
				return [...ganttItem(r, row, r.task), ...items];
			}),
			...date("gantt rangeStart", start),
			...date("gantt rangeEnd", end),
			inOrder(start, end) || "gantt rangeEnd must be after rangeStart.",
			...date("gantt today", st.today || void 0),
			...(st.shading ?? []).flatMap((s, i) => [s.start, s.end].flatMap((d) => date(`gantt shading[${i}] date`, d))),
			...(st.dateLines ?? []).flatMap((l, i) => date(`gantt dateLines[${i}].date`, l.date)),
			...(st.ownerBrackets ?? []).flatMap(bracket),
			...badAnchors(st.rows).map((b) => `gantt ${b} names no item: use "row:N:K|start" or "|end", or a task name only one row has.`)
		];
	},
	tornado: () => [],
	bubble(st) {
		const groups = st.groups?.map((g) => g.name);
		const labels = st.points.map((p) => p.label);
		const { yMin, yMax, xMin, xMax, yBreak } = st;
		const group = (at, name) => groups ? ref(at, name, groups) : [];
		return [
			yMin === void 0 || yMax === void 0 || yMin < yMax || "bubble yMin must be below yMax.",
			xMin === void 0 || xMax === void 0 || xMin < xMax || "bubble xMin must be below xMax.",
			!st.xLog || xMin === void 0 || xMin > 0 || "bubble xMin must be above 0 on a log x axis.",
			!yBreak || yBreak.from < yBreak.to || "bubble yBreak from must be below to.",
			!yBreak || !st.yLog || "bubble yBreak needs a linear value axis; a log axis has no break.",
			...st.points.flatMap((pt) => {
				const at = `bubble point "${pt.label}"`;
				return [
					st.kind === "scatter" || pt.size !== void 0 && pt.size > 0 || `Bubble "${pt.label}" needs a size above 0: a bubble chart scales its area by size (only kind "scatter" leaves size out).`,
					!st.xLog || pt.x > 0 || `${at} needs x > 0 on a log axis.`,
					!st.yLog || pt.y > 0 || `${at} needs y > 0 on a log axis.`,
					...group(`${at} group`, pt.group)
				];
			}),
			...(st.front ?? []).flatMap((l, i) => ref(`bubble front[${i}]`, l, labels)),
			...(st.partitions ?? []).flatMap((p, i) => ("from" in p ? [p.from, p.to] : []).filter((e) => typeof e === "string").flatMap((e) => ref(`bubble partitions[${i}] end`, e, labels))),
			...(st.legendHidden ?? []).flatMap((n, i) => group(`bubble legendHidden[${i}]`, n))
		];
	},
	sankey: (st) => st.links.map((l) => l.source !== l.target || `Sankey link cannot self-loop on "${l.source}".`),
	table(st) {
		const n = st.columns.length;
		const headers = st.columns.map((c) => c.header);
		return [
			...st.rows.map((r) => r.length <= n || `Table row "${String(r[0])}" has ${r.length} cells for ${n} columns.`),
			...(st.groups ?? []).flatMap((g) => ends(`table group "${g.label}"`, g, headers)),
			...st.rows.flatMap((r, ri) => r.flatMap((v, ci) => ci < n && resolveKind(st, ri, ci) === "rating" && v !== null && String(v).trim() !== "" && !ratingOf(v) ? [`table rating in row "${String(r[0])}", column "${st.columns[ci].header}" is ${show(v)}: ${useOneOf(v, RATINGS)}`] : []))
		];
	},
	logoWall(st) {
		const names = st.groups.flatMap((g) => g.logos);
		return [
			...[...new Set(names.filter((n, i) => names.indexOf(n) !== i))].map((n) => `logoWall logo ${show(n)} appears more than once; a name appears once on the wall.`),
			...(st.highlight ?? []).map((n) => names.includes(n) || `logoWall highlight ${show(n)} is not a logo on the wall.${didYouMean(n, names)}`),
			st.perRow === void 0 || Number.isInteger(st.perRow) && st.perRow >= 1 || `logoWall perRow is ${show(st.perRow)}; use a whole number of at least 1.`
		];
	},
	agenda(st) {
		const titles = st.chapters.map((c) => c.title);
		return [...ref("agenda current", st.current ?? void 0, titles), unique(titles) || "agenda chapter titles must be unique."];
	},
	processFlow(st) {
		const labels = st.steps.map((s) => s.label);
		return [
			unique(labels) || "processFlow step labels must be unique.",
			...ref("processFlow current", st.current ?? void 0, labels),
			...(st.groups ?? []).flatMap((g) => ends(`processFlow group "${g.label}"`, g, labels)),
			...(st.cells ?? []).flatMap((c) => ends(`processFlow text box in "${c.row}"`, c, labels)),
			...(st.rowGroups ?? []).flatMap((g) => ends(`processFlow rowGroup "${g.label}"`, g, (st.rows ?? []).map((r) => r.title)))
		];
	},
	pie({ slices, holePct: hole, pulled }) {
		const labels = slices.map((s) => s.label);
		return [
			slices.some((s) => s.value > 0) || "pie needs at least one slice above 0.",
			!hole || hole >= 10 && hole <= 90 || "pie holePct is 0 (pie) or 10 to 90 (doughnut).",
			...ref("pie pulled slice", pulled, labels)
		];
	},
	heatmap: (st) => [...matrixChecks(st), !st.domain || st.domain[0] < st.domain[1] || "Heatmap domain must increase."],
	bump: matrixChecks,
	smallMultiples: matrixChecks,
	boxPlot: () => [],
	treemap: (st) => [st.items.some((i) => i.value > 0) || "Treemap needs a positive value."],
	funnel: (st) => [st.items.some((i) => i.value > 0) || "Funnel needs a positive value."],
	symbol: () => []
};
/** Specs that render but probably not as meant. */
var WARNINGS = {
	stackedColumn: (st) => [...dupLabels("stackedColumn", st.columns), st.orientation !== "bar" || !st.series.some((s) => s.type === "table") || "Horizontal bars do not display table series."],
	waterfall: (st) => dupLabels("waterfall", st.columns),
	mekko: (st) => [st.axis === "unit" || st.columns.every((c) => c.width === void 0) || "mekko columns set width, which only axis \"unit\" uses: on the percent axis a column is as wide as the total of its values."],
	gantt: ganttToday
};
/** Validates a chart spec and returns actionable errors before PPTX generation. */
function validateChartSpec(spec) {
	const kind = spec?.kind;
	const fail = (error) => ({
		ok: false,
		errors: [error],
		warnings: []
	});
	if (!SPEC_KINDS.includes(kind)) return fail(`Unknown chart kind ${show(kind)}; ${useOneOf(kind, SPEC_KINDS)}`);
	if (!isObj(spec.state)) return fail(`${kind} needs a state object.`);
	const schema = schemaErrors(spec);
	const found = [!("numberFormat" in spec.state) || `${kind} numberFormat is gone: set locale (a BCP 47 tag such as "de-DE") for the decimal mark and grouping, and grouping: false to print thousands ungrouped.`, typeof spec.state.locale !== "string" || isLocale(spec.state.locale) || `${kind} locale ${show(spec.state.locale)} is not a BCP 47 language tag; use one such as "en-US", "en-GB" or "de-DE".`];
	let warnings = [];
	try {
		found.push(...CHECKS[kind](spec.state));
		warnings = failed(WARNINGS[kind]?.(spec.state) ?? []);
	} catch (e) {
		if (schema.length === 0) throw e;
	}
	const errors = [...schema, ...failed(found)];
	return errors.length === 0 ? {
		ok: true,
		warnings
	} : {
		ok: false,
		errors,
		warnings
	};
}
// src/core/compile.ts
/** Gives each series without a color the palette's colour for its position. */
function paint$1(list, pal) {
	const ramp = [.../* @__PURE__ */ new Set([
		...pal.series,
		...pal.stepSeries,
		"#94A3B8",
		"#475569",
		"#E2E8F0"
	])];
	return list.map((ser, i) => ({
		...ser,
		color: ser.color || ramp[i % ramp.length]
	}));
}
/** One group per distinct point group, in order of first appearance. */
function groupsOf(points, pal) {
	const names = [...new Set(points.map((pt) => pt.group))];
	const ramp = pal ? null : [
		"#1F5FD6",
		"#8DB8F2",
		"#D0D0D0"
	];
	const groups = names.map((name, i) => ({
		name,
		color: ramp ? ramp[i % ramp.length] : ""
	}));
	return pal ? paint$1(groups, pal) : groups;
}
/** An empty annotation colour takes its series' colour (football field bars) or the default (error bar, value line). */
function blankColors(merged) {
	const colorOf = (name) => merged.series.find((s) => s.name === name)?.color || "#334155";
	merged.errorBars = merged.errorBars?.map((b) => ({
		...b,
		color: b.color || ((b.weight ?? 0) >= 4 ? colorOf(b.from) : void 0)
	}));
	if (merged.valueLine && !merged.valueLine.color) merged.valueLine = {
		...merged.valueLine,
		color: void 0
	};
}
var standard = {
	widthPt: 864,
	heightPt: 392
};
var DEFINITIONS = {
	stackedColumn: {
		scene: familyScene,
		defaults: { ...standard },
		finish: (merged, st, pal) => {
			merged.cagrArrows = st.cagrArrows ?? [];
			merged.diffArrows = st.diffArrows ?? [];
			if (pal) merged.series = paint$1(merged.series, pal);
			blankColors(merged);
		}
	},
	waterfall: {
		scene: waterfallScene,
		defaults: {
			...standard,
			totalColor: "#2563EB"
		},
		finish: (merged, st, pal) => {
			merged.arrows = st.arrows ?? [];
			if (pal && !st.totalColor) merged.totalColor = pal.total;
			if (pal) merged.series = paint$1(merged.series, pal);
		}
	},
	mekko: {
		scene: mekkoScene,
		defaults: { ...standard },
		finish: (merged, _st, pal) => {
			if (pal) merged.series = paint$1(merged.series, pal);
		}
	},
	gantt: {
		scene: ganttScene,
		defaults: {
			...standard,
			accentColor: "#000000",
			summaryColor: "#000000",
			milestoneColor: "#000000"
		}
	},
	tornado: {
		scene: tornadoScene,
		defaults: {
			...standard,
			mode: "tornado",
			leftSeries: {
				name: "Downside (-10% driver)",
				color: "#B91C1C"
			},
			rightSeries: {
				name: "Upside (+10% driver)",
				color: "#1E3A5F"
			}
		},
		finish: (merged, _st, pal) => {
			if (!pal) return;
			const [left, right] = paint$1([merged.leftSeries, merged.rightSeries], pal);
			merged.leftSeries = left;
			merged.rightSeries = right;
		}
	},
	bubble: {
		scene: bubbleScene,
		defaults: {
			...standard,
			xAxisTitle: "",
			yAxisTitle: ""
		},
		finish: (merged, st, pal) => {
			if (!st.groups) merged.groups = groupsOf(st.points, pal);
			else if (pal) merged.groups = paint$1(merged.groups, pal);
		}
	},
	sankey: {
		scene: sankeyScene,
		defaults: { ...standard },
		finish: (merged, st, pal) => {
			if (pal && !st.colors) merged.colors = [...pal.series, ...pal.stepSeries];
		}
	},
	table: {
		scene: tableScene,
		defaults: { ...standard },
		finish: (merged, st, pal) => {
			if (pal && !st.accentColor) merged.accentColor = pal.series[0];
			if (!merged.accentColor) merged.accentColor = "#000000";
			if (!merged.barColor) merged.barColor = "#D9D9D9";
		}
	},
	logoWall: {
		scene: logoWallScene,
		defaults: {
			...standard,
			layout: "columns",
			accentColor: "#A61C1C"
		},
		finish: (merged, st, pal) => {
			merged.highlight = st.highlight ?? [];
			if (pal && !st.accentColor) merged.accentColor = pal.series[0];
		}
	},
	agenda: {
		scene: agendaScene,
		defaults: {
			...standard,
			agendaId: "agenda",
			highlightColor: "#A61C1C",
			fillColor: "#E7E6E6"
		},
		finish: (merged, st, pal) => {
			merged.current = st.current ?? null;
			if (pal && !st.highlightColor) merged.highlightColor = pal.total;
		}
	},
	processFlow: {
		scene: processFlowScene,
		defaults: {
			...standard,
			numbered: true,
			showRowTitles: true,
			striping: "none",
			stepColor: "#A61C1C",
			groupColor: "#7F1D1D"
		},
		finish: (merged, st, pal) => {
			merged.current = st.current ?? null;
			merged.rows = st.rows ?? [];
			merged.groups = st.groups ?? [];
			if (pal && !st.stepColor) merged.stepColor = pal.total;
			if (pal && !st.groupColor) merged.groupColor = pal.series[0];
		}
	},
	pie: {
		scene: pieScene,
		defaults: {
			widthPt: 416,
			heightPt: 300,
			holePct: 50,
			order: "sheet-cw",
			rotation: 0,
			labelContent: "percent",
			categories: "outside",
			colors: [
				"#1E3A5F",
				"#2E6F9E",
				"#7CB4D8",
				"#CBD5E1",
				"#64748B",
				"#94A3B8"
			]
		},
		finish: (merged, st, pal) => {
			if (pal && !st.colors) merged.colors = [...pal.series, ...pal.stepSeries];
		}
	},
	heatmap: {
		scene: heatmapScene,
		defaults: standard,
		finish: (s, _, pal) => {
			if (pal && !s.colors) s.colors = [...pal.series];
		}
	},
	bump: {
		scene: bumpScene,
		defaults: standard,
		finish: (s, _, pal) => {
			if (pal && !s.colors) s.colors = [...pal.series];
		}
	},
	smallMultiples: {
		scene: smallMultiplesScene,
		defaults: standard,
		finish: (s, _, pal) => {
			if (pal && !s.colors) s.colors = [...pal.series];
		}
	},
	boxPlot: {
		scene: boxPlotScene,
		defaults: standard,
		finish: (s, _, pal) => {
			if (pal && !s.colors) s.colors = [...pal.series];
		}
	},
	funnel: {
		scene: funnelScene,
		defaults: standard,
		finish: (s, _, pal) => {
			if (pal && !s.colors) s.colors = [...pal.series];
		}
	},
	treemap: {
		scene: treemapScene,
		defaults: standard,
		finish: (s, _, pal) => {
			if (pal && !s.colors) s.colors = [...pal.series];
		}
	},
	symbol: {
		scene: symbolScene,
		defaults: {
			widthPt: 18,
			heightPt: 18,
			fill: .5,
			mark: "check",
			color: "#000000"
		},
		finish: (merged, st, pal) => {
			if (pal && !st.color) merged.color = pal.total;
		}
	}
};
function resolveState(spec, options) {
	const entry = DEFINITIONS[spec.kind];
	const check = validateChartSpec(spec);
	if (!check.ok) throw new Error(`Invalid ${spec.kind} chart spec:\n- ${check.errors.join("\n- ")}`);
	const merged = {
		...structuredClone(entry.defaults),
		...spec.state
	};
	if (options.width !== void 0) merged.widthPt = options.width;
	if (options.height !== void 0) merged.heightPt = options.height;
	if (options.locale && !spec.state.locale) merged.locale = options.locale;
	if (options.grouping !== void 0 && spec.state.grouping === void 0) merged.grouping = options.grouping;
	for (const key of [
		"widthPt",
		"heightPt",
		"fontSize"
	]) {
		const v = merged[key];
		if (key === "fontSize" && spec.kind === "table" && v === "fit") continue;
		if (v !== void 0 && (typeof v !== "number" || !Number.isFinite(v) || v <= 0)) throw new RangeError(`${key} must be finite and positive`);
	}
	if (typeof merged.locale === "string" && !isLocale(merged.locale)) throw new RangeError("Invalid locale");
	const pal = options.palette ? PALETTES[options.palette] : null;
	const state = merged;
	entry.finish?.(state, spec.state, pal);
	return state;
}
/** Resolve the same defaults and formatting as insertChart, without creating a slide. */
function compile(spec, options = {}) {
	if (spec.kind === "composition") {
		const state = resolveState(spec.spec, options);
		return withNumberStyle(state, () => familyScene(state, [...spec.layers, ...options.overlays ?? []]));
	}
	if (options.overlays?.length && spec.kind !== "waterfall" && spec.kind !== "stackedColumn") throw new Error("Overlays require a Cartesian or waterfall chart");
	return layout(spec, options);
}
function layout(spec, options) {
	const state = resolveState(spec, options);
	return withNumberStyle(state, () => DEFINITIONS[spec.kind].scene(state, options.overlays));
}
// src/core/insert.ts
function analyticComponent(kind) {
	return {
		type: "reducto." + kind,
		fallback: (state) => chartFallback(state, (slide) => emit(compile({
			kind,
			state
		}), slide))
	};
}
var COMPONENTS = {
	stackedColumn: stackedColumnComponent,
	waterfall: waterfallComponent,
	mekko: mekkoComponent,
	gantt: ganttComponent,
	tornado: tornadoComponent,
	bubble: bubbleMatrixComponent,
	sankey: sankeyComponent,
	table: tableComponent,
	logoWall: logoWallComponent,
	agenda: agendaComponent,
	processFlow: processFlowComponent,
	pie: pieComponent,
	heatmap: analyticComponent("heatmap"),
	bump: analyticComponent("bump"),
	smallMultiples: analyticComponent("smallMultiples"),
	boxPlot: analyticComponent("boxPlot"),
	funnel: analyticComponent("funnel"),
	treemap: analyticComponent("treemap"),
	symbol: symbolComponent
};
/** A sample state's units, titles and annotations describe its data, so a new chart does not inherit them. */
var SAMPLE_KEYS = [
	...[
		"unitPrefix",
		"unitSuffix",
		"decimals",
		"secondaryUnit",
		"sizeTitle",
		"xSplit",
		"ySplit"
	],
	...[
		"xPrefix",
		"xSuffix",
		"yPrefix",
		"ySuffix",
		"sizePrefix",
		"sizeSuffix",
		"quadrants"
	],
	...[
		"xAxisTitle",
		"yAxisTitle",
		"cagrArrows",
		"diffArrows",
		"arrows",
		"valueLine",
		"valueBreak"
	],
	...[
		"categoryBreaks",
		"errorBars",
		"segmentLabels",
		"bracket",
		"baseLabel",
		"shading"
	]
];
function sampleFree(defaults) {
	const out = structuredClone(defaults);
	for (const k of SAMPLE_KEYS) {
		const v = out[k];
		if (v === void 0) continue;
		if (Array.isArray(v)) out[k] = [];
		else if (k.endsWith("Title")) out[k] = "";
		else delete out[k];
	}
	return out;
}
/** Inserts a validated chart onto an existing `PowerPointPresentation`. */
async function insertChart(deck, spec, options = {}) {
	const component = COMPONENTS[spec.kind];
	const state = resolveState(spec, options);
	if (deck.slides.items.length === 0) deck.slides.add();
	const slideIndex = options.slide ?? 0;
	const slide = deck.slides.items[slideIndex];
	if (!slide) throw new Error(`Slide ${slideIndex} does not exist`);
	if (spec.kind === "stackedColumn" && !options.grouped) {
		const id = options.id ?? componentId();
		const at = {
			left: options.left ?? 48,
			top: options.top ?? 96
		};
		withNumberStyle(state, () => renderStackedColumn(slide, state, at, id));
		const box = {
			...at,
			width: state.widthPt,
			height: state.heightPt
		};
		return {
			id,
			type: component.type,
			slide: slideIndex,
			state,
			box
		};
	}
	const info = await insertComponent(deck, component, state, options);
	const shape = slide.shapes.items.find((s) => s.name === `${info.type}:${info.id}`);
	if (!shape) throw new Error(`${info.type}:${info.id} is not on slide ${slideIndex}`);
	const box = {
		left: shape.left,
		top: shape.top,
		width: shape.width,
		height: shape.height
	};
	return {
		id: info.id,
		type: info.type,
		slide: info.slide,
		state: info.state,
		box,
		component: info
	};
}
var kindOfType = (type) => Object.keys(COMPONENTS).find((k) => COMPONENTS[k].type === type);
var tagOf = (s, key) => s.tags.items.find((t) => t.key === key)?.value;
/** Every chart element in an opened deck, component carriers and native column charts alike. */
function readCharts(deck) {
	const out = [];
	for (const info of listComponents(deck)) {
		const kind = kindOfType(info.type);
		if (kind && info.state) out.push({
			id: info.key,
			kind,
			slide: info.slide,
			state: info.state
		});
	}
	deck.slides.items.forEach((slide, si) => {
		for (const shape of slide.shapes.items) {
			const raw = tagOf(shape, "CHART_STATE");
			const id = tagOf(shape, "CHART_ID");
			if (!raw || !id) continue;
			out.push({
				id,
				kind: "stackedColumn",
				slide: si,
				state: JSON.parse(raw).state
			});
		}
	});
	return out;
}
/** Redraws a chart in an opened deck with \`patch\` merged over its state, as a datasheet edit does. */
async function updateChart(deck, id, patch) {
	const found = readCharts(deck).find((c) => c.id === id);
	if (!found) throw new Error(`No chart element ${id} in this deck`);
	const state = {
		...found.state,
		...patch
	};
	const check = validateChartSpec({
		kind: found.kind,
		state
	});
	if (!check.ok) throw new Error(`Invalid ${found.kind} update:\n- ${check.errors.join("\n- ")}`);
	const slide = deck.slides.items[found.slide];
	const mine = slide.shapes.items.filter((s) => tagOf(s, "CHART_ID") === id);
	if (mine.length === 0) {
		await updateComponent(deck, COMPONENTS[found.kind], id, state);
		return {
			...found,
			state
		};
	}
	const { offset } = JSON.parse(mine.map((s) => tagOf(s, "CHART_STATE")).find(Boolean));
	for (const s of mine) s.delete();
	withNumberStyle(state, () => renderStackedColumn(slide, state, offset, id));
	return {
		...found,
		state
	};
}
/**
* Folds edits made in PowerPoint's own chart data (a native chart cache) back into each column chart's state and
* redraws its labels; returns how many it redrew.
*/
async function syncNativeEdits(deck) {
	let n = 0;
	for (const slide of deck.slides.items) for (const shape of slide.shapes.items) {
		const raw = tagOf(shape, "CHART_STATE");
		const id = tagOf(shape, "CHART_ID");
		if (!raw || !id || shape.type !== "Chart") continue;
		const { state, native } = JSON.parse(raw);
		if (!native) continue;
		const columns = state.columns.map((col) => ({
			...col,
			values: [...col.values]
		}));
		let changed = false;
		for (const ser of shape.getChart().series.items) {
			const si = state.series.findIndex((x) => x.name === ser.name);
			const was = native[ser.name ?? ""];
			if (si < 0 || !was) continue;
			ser.values.forEach((v, ci) => {
				const col = columns[ci];
				if (!col || v === was[ci] || was[ci] !== col.values[si]) return;
				col.values[si] = v;
				changed = true;
			});
		}
		if (!changed) continue;
		await updateChart(deck, id, { columns });
		n++;
	}
	return n;
}
// src/core/deck-tools.ts
/** Save Slides: the slides at \`indices\` (0-based) as a new .pptx. */
async function saveSlides(deck, indices) {
	const slides = indices.map((i) => {
		const s = deck.slides.items[i];
		if (!s) throw new Error(`Slide ${i} does not exist`);
		return s;
	});
	const b64 = await deck.slides.exportAsBase64Presentation(slides);
	const out = await deck.constructor.fromBytes(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)));
	const used = new Set(out.slides.items.map((s) => s.layout.id));
	for (const m of out.slideMasters.items) for (const l of [...m.layouts.items]) if (!used.has(l.id)) l.delete();
	return out.toBytes();
}
var hex = (v) => "#" + v.replace(/^#/, "").toUpperCase();
/** Reads a style file's color schemes; each fill is \`<color rgb>\` or DrawingML \`<a:srgbClr val>\`. */
function parseStyleFile(xml) {
	const palettes = {};
	for (const m of xml.matchAll(/<(?:\w+:)?colorScheme\b[^>]*\bname="([^"]*)"[^>]*>([\s\S]*?)<\/(?:\w+:)?colorScheme>/g)) {
		const colors = [...m[2].matchAll(/<(?:\w+:)?(?:color\b[^>]*\brgb|srgbClr\b[^>]*\bval)="#?([0-9A-Fa-f]{6})"/g)];
		palettes[m[1]] = colors.map((c) => hex(c[1]));
	}
	return { palettes };
}
/** Colors series, slices or groups in order from a style file's scheme (Fill Scheme). */
function applyScheme(items, scheme) {
	return items.map((it, i) => ({
		...it,
		color: scheme[i % scheme.length]
	}));
}
/** File name, path and slide number fields: \`{fileName}\`, \`{path}\` and \`{slideNumber}\` in any text. */
function applyFields(deck, fields) {
	let n = 0;
	[...deck.slideMasters.items.flatMap((m) => [m, ...m.layouts.items]).map((h) => ({
		shapes: h.shapes,
		i: -1
	})), ...deck.slides.items.map((s, i) => ({
		shapes: s.shapes,
		i
	}))].forEach(({ shapes, i }) => {
		const all = {
			...fields,
			...i >= 0 ? { slideNumber: String(i + 1) } : {}
		};
		for (const shape of shapes.items) {
			const range = shape.textFrame?.textRange;
			const text = range?.text;
			if (!range || !text || !text.includes("{")) continue;
			const next = text.replace(/\{(\w+)\}/g, (whole, k) => all[k] ?? whole);
			if (next !== text) {
				range.text = next;
				n++;
			}
		}
	});
	return n;
}
/** Glyphs for Insert Symbol. */
var GLYPHS = {
	check: "✓",
	cross: "✗",
	arrowUp: "↑",
	arrowDown: "↓",
	arrowRight: "→",
	arrowUpRight: "↗",
	arrowDownRight: "↘",
	harvey0: "○",
	harvey1: "◔",
	harvey2: "◑",
	harvey3: "◕",
	harvey4: "●",
	star: "★",
	dot: "•",
	delta: "Δ",
	approx: "≈"
};
/** Appends a glyph to a shape's text. */
function insertGlyph(shape, glyph) {
	shape.textFrame.textRange.text = shape.textFrame.textRange.text + GLYPHS[glyph];
}
/** Gives every agenda copy with \`agendaId\` a new chapter list; a copy whose chapter was renamed follows it by index. */
async function updateAgenda(deck, agendaId, chapters) {
	const copies = readCharts(deck).filter((c) => c.kind === "agenda" && c.state.agendaId === agendaId);
	for (const c of copies) {
		const prev = c.state;
		const at = prev.chapters.findIndex((ch) => ch.title === prev.current);
		const current = prev.current == null ? null : (chapters.find((ch) => ch.title === prev.current) ?? chapters[at])?.title ?? null;
		await updateChart(deck, c.id, {
			chapters,
			current
		});
	}
	return copies.length;
}
var COLOR_KEYS = /* @__PURE__ */ new Set([
	"color",
	"totalColor",
	"accentColor",
	"summaryColor",
	"milestoneColor",
	"highlightColor",
	"fillColor"
]);
/** Clears colours so the destination palette paints them (Use Destination Formatting). */
function stripColors(v) {
	if (Array.isArray(v)) return v.map(stripColors);
	if (!v || typeof v !== "object") return v;
	return Object.fromEntries(Object.entries(v).flatMap(([k, x]) => COLOR_KEYS.has(k) ? k === "color" ? [[k, ""]] : [] : [[k, stripColors(x)]]));
}
/** A chart library: named chart specs to search and insert with their own or the destination's formatting. */
var ChartLibrary = class ChartLibrary {
	#items = /* @__PURE__ */ new Map();
	save(name, spec, opts = {}) {
		this.#items.set(name, {
			spec: structuredClone(spec),
			tags: opts.tags ?? []
		});
	}
	remove(name) {
		this.#items.delete(name);
	}
	/** Names whose name, tags or kind contain \`query\`. */
	search(query = "") {
		const q = query.toLowerCase();
		return [...this.#items].filter(([n, e]) => [
			n,
			e.spec.kind,
			...e.tags
		].some((s) => s.toLowerCase().includes(q))).map(([n]) => n);
	}
	get(name) {
		return this.#items.get(name)?.spec;
	}
	async insert(deck, name, opts = {}) {
		const entry = this.#items.get(name);
		if (!entry) throw new Error(`No library item "${name}"; have ${[...this.#items.keys()].join(", ")}`);
		const { formatting = "source", ...rest } = opts;
		return insertChart(deck, formatting === "destination" ? stripColors(entry.spec) : entry.spec, rest);
	}
	toJSON() {
		return Object.fromEntries(this.#items);
	}
	static fromJSON(json) {
		const lib = new ChartLibrary();
		for (const [n, e] of Object.entries(json)) lib.save(n, e.spec, { tags: e.tags });
		return lib;
	}
};
/** The locale of every chart in the presentation (a BCP 47 tag such as "en-GB"): each redraws its dates in it. */
async function setLocale(deck, locale) {
	const charts = readCharts(deck);
	for (const c of charts) await updateChart(deck, c.id, { locale });
	return charts.length;
}
/**
* How every chart in the presentation prints numbers: its `locale` (decimal mark and grouping, and its dates too)
* and whether thousands are grouped (`grouping`). Each chart redraws; a field left out keeps the chart's own.
*/
async function setNumberFormat(deck, style) {
	const charts = readCharts(deck);
	const patch = Object.fromEntries(Object.entries(style).filter(([, v]) => v !== void 0));
	for (const c of charts) await updateChart(deck, c.id, patch);
	return charts.length;
}
// src/core/numbers.ts
/** Excel helpers as pure functions: rounding that keeps totals and the CAGR. */
/** Rounds to `decimals` so the parts still sum to `total` (default: their rounded sum), moving the fewest units. */
function roundFlexibly(values, decimals = 0, total) {
	const k = 10 ** decimals;
	const scaled = values.map((v) => v * k);
	const floors = scaled.map(Math.floor);
	let short = Math.round((total ?? values.reduce((a, b) => a + b, 0)) * k) - floors.reduce((a, b) => a + b, 0);
	const order = scaled.map((v, i) => ({
		i,
		frac: v - floors[i]
	})).sort((a, b) => short >= 0 ? b.frac - a.frac : a.frac - b.frac);
	const out = [...floors];
	for (let j = 0; short !== 0 && order.length > 0; j = (j + 1) % order.length) {
		out[order[j].i] += Math.sign(short);
		short -= Math.sign(short);
	}
	return out.map((v) => +(v / k).toFixed(decimals));
}
/** Compound annual growth from `start` to `end` over `periods` years. */
function cagr(start, end, periods) {
	return (end / start) ** (1 / periods) - 1;
}
/** Forced rounding: up, down or to the nearest multiple of `multiple` (0.1, 0.5, 5…). */
function roundTo(value, multiple, mode = "nearest") {
	const q = value / multiple;
	const n = mode === "up" ? Math.ceil(q - 1e-9) : mode === "down" ? Math.floor(q + 1e-9) : Math.round(q);
	const digits = Math.max(0, -Math.floor(Math.log10(multiple)) + 1);
	return +(n * multiple).toFixed(digits);
}
// src/core/catalog.ts
/** Machine-readable catalog of supported corporate chart generators for agent discovery. */
var CHART_CATALOG = [
	{
		kind: "stackedColumn",
		componentType: "reducto.stackedColumn",
		name: "Column / Bar / Line / Area / Combination",
		rendering: "native-chart+shapes",
		bestFor: "Time-series evolution, revenue mix, side-by-side comparisons (clustered), ranked players (bar, sorted), price curves (line), mix over time (area: area true, stacked or 100%), revenue with margin (combination) and valuation ranges (football field: bar orientation, line series, errorBars).",
		keyAnnotations: [
			"series[].type: column | line | net | table; axis: primary | secondary; marker; smooth; lineStyle; labels",
			"errorBars: [{ from, to, weight }] between two series",
			"orientation: column | bar",
			"dateAxis projects ISO dates by elapsed time on lines. averageLines recompute on edits and accept series and weightBy.",
			"area: true draws the stacked or 100% layout as areas",
			"layout: stacked | 100% | clustered",
			"categoryOrder: sheet | reverse | descending | ascending",
			"segmentOrder: sheet | reverse",
			"Series labels in place of a legend",
			"CAGR arrows",
			"Delta/level difference arrows",
			"Segment % / value labels",
			"Totals",
			"Connectors",
			"Value line",
			"Managed legend"
		]
	},
	{
		kind: "waterfall",
		componentType: "reducto.waterfall",
		name: "Stacked Waterfall (Bridge)",
		rendering: "native-shapes",
		bestFor: "P&L bridges (Revenue -> Gross Margin -> EBIT), variance analysis, and cash flow walks.",
		keyAnnotations: [
			"Horizontal bars with optional reverseRows, or vertical columns",
			"Subtotals & Totals",
			"Stacked step series",
			"Connectors",
			"Difference arrows (% or Δ)"
		]
	},
	{
		kind: "mekko",
		componentType: "reducto.mekko",
		name: "Marimekko (Mekko)",
		rendering: "native-shapes",
		bestFor: "2D market sizing (region width × product mix height) and competitive share maps.",
		keyAnnotations: [
			"Proportional column widths",
			"Ridge outline, gridlines and unit-axis maximum, mean or weighted mean",
			"Segment % & absolute labels",
			"Share span bracket"
		]
	},
	{
		kind: "gantt",
		componentType: "reducto.gantt",
		name: "Gantt / Project Timeline",
		rendering: "native-shapes",
		bestFor: "Transformation roadmaps, M&A integration plans, and executive milestone tracking.",
		keyAnnotations: [
			"Quarter/Month header",
			"Workstream bands",
			"Phase bars with % progress",
			"Milestones",
			"Today line",
			"Owner column",
			"Harvey Balls"
		]
	},
	{
		kind: "tornado",
		componentType: "reducto.tornado",
		name: "Tornado / Butterfly",
		rendering: "native-shapes",
		bestFor: "Valuation/EBITDA sensitivity analysis (tornado) or head-to-head factor comparisons (butterfly).",
		keyAnnotations: [
			"Zero/base spine",
			"Auto-sort by swing",
			"Total swing column",
			"Direct labels"
		]
	},
	{
		kind: "bubble",
		componentType: "reducto.bubble",
		name: "Bubble 2×2 Strategic Matrix / Scatter",
		rendering: "native-shapes",
		bestFor: "Growth-share portfolios, competitive positioning, initiative prioritization; kind scatter plots two measures without sizes.",
		keyAnnotations: [
			"2×2 quadrant dividers",
			"Corner quadrant labels",
			"Area-proportional bubbles",
			"Group legend",
			"Scatter markers, a shape per group"
		]
	},
	{
		kind: "sankey",
		componentType: "reducto.sankey",
		name: "Sankey Flow",
		rendering: "native-shapes",
		bestFor: "Income statement flows, customer funnel attribution, and capital/energy allocation.",
		keyAnnotations: [
			"Native Bézier flow ribbons",
			"Multi-stage node totals",
			"Auto-colored links"
		]
	},
	{
		kind: "table",
		componentType: "reducto.table",
		name: "Table",
		rendering: "native-shapes",
		bestFor: "Player benchmarks, option scorecards and capability matrices next to the numbers.",
		keyAnnotations: [
			"Auto-sized columns",
			"Harvey balls",
			"Checkboxes",
			"Inline bars",
			"Ruled header"
		]
	},
	{
		kind: "table",
		componentType: "reducto.table",
		name: "Trends table",
		rendering: "native-shapes",
		bestFor: "Market trends and what they mean for the business, each rated from negative to positive.",
		keyAnnotations: [
			"Block row headers (rowHeader: block)",
			"Bulleted cells with **bold** words",
			"Rating arrows with a legend",
			"Bar column headers, dashed rules",
			"Column width weights"
		],
		sample: "DEFAULT_TRENDS_TABLE"
	},
	{
		kind: "table",
		componentType: "reducto.table",
		name: "Tick matrix",
		rendering: "native-shapes",
		bestFor: "Which players cover which steps or capabilities: a tick per covered cell.",
		keyAnnotations: [
			"Chevron column headers (header: chevron)",
			"Group bars over runs of columns",
			"Ticks (tick cells)",
			"Tinted row headers (rowHeader: tint)"
		],
		sample: "DEFAULT_TICK_MATRIX"
	},
	{
		kind: "logoWall",
		componentType: "reducto.logo-wall",
		name: "Logo wall",
		rendering: "native-shapes",
		bestFor: "The players of a market as a wall of company logos sorted into groups; a placeholder per logo, named after it, for real logos later.",
		keyAnnotations: [
			"Groups side by side under header bars (layout: columns) or stacked beside label blocks (layout: rows)",
			"One placeholder size and one name size for the whole wall",
			"perRow: logos per row in every group (automatic by default)",
			"highlight: names drawn with an accent border and bold text"
		]
	},
	{
		kind: "agenda",
		componentType: "reducto.agenda",
		name: "Agenda",
		rendering: "native-shapes",
		bestFor: "Table of contents and the chapter divider repeated before each section.",
		keyAnnotations: [
			"Current chapter and its parents highlighted",
			"Collapsed subchapters",
			"One chapter list shared by every copy"
		]
	},
	{
		kind: "processFlow",
		componentType: "reducto.processFlow",
		name: "Process Flow",
		rendering: "native-shapes",
		bestFor: "Project phases, value chains and workplans: a pentagon and chevrons over a table of text boxes.",
		keyAnnotations: [
			"Numbered steps",
			"Group bars spanning steps (phases, workstreams)",
			"Row titles (what / how / who)",
			"Current step highlighted, others muted",
			"Row or column striping",
			"Text boxes that span steps, with their own fill"
		]
	},
	{
		kind: "processFlow",
		componentType: "reducto.processFlow",
		name: "Value chain",
		rendering: "native-shapes",
		bestFor: "A value chain: steps under phase groups, core processes as boxes, support activities spanning all steps.",
		keyAnnotations: [
			"Row groups: labels on end with a bracket",
			"Accent-filled boxes and a legend saying what they mean",
			"Empty cells draw no box",
			"Rows that span every step"
		],
		sample: "DEFAULT_VALUE_CHAIN"
	},
	{
		kind: "pie",
		componentType: "reducto.pie",
		name: "Pie / Doughnut",
		rendering: "native-chart+shapes",
		bestFor: "Shares of one total with few slices: mix, split of a sample, revenue by segment.",
		keyAnnotations: [
			"Doughnut hole size (0 draws a pie)",
			"One slice pulled out",
			"Slice order: sheet order either way, ascending or descending",
			"Rotation",
			"Labels: percent, value or both; inside when they fit",
			"Category labels outside with leader lines, or a legend",
			"Title in the doughnut hole"
		]
	},
	{
		kind: "heatmap",
		componentType: "reducto.heatmap",
		name: "Heatmap",
		rendering: "native-shapes",
		bestFor: "Compare values across a matrix using a shared color scale.",
		keyAnnotations: ["Rows of values by column, optional [min, max] domain"]
	},
	{
		kind: "bump",
		componentType: "reducto.bump",
		name: "Bump chart",
		rendering: "native-shapes",
		bestFor: "Track changes in rank over successive periods.",
		keyAnnotations: ["Highest value first unless ascending is true"]
	},
	{
		kind: "smallMultiples",
		componentType: "reducto.smallMultiples",
		name: "Small multiples",
		rendering: "native-shapes",
		bestFor: "Compare aligned trends or bars across a grid with a shared value scale.",
		keyAnnotations: ["Set across and mark (line or bar)"]
	},
	{
		kind: "boxPlot",
		componentType: "reducto.boxPlot",
		name: "Box and whisker",
		rendering: "native-shapes",
		bestFor: "Compare distributions, medians and outliers from raw observations.",
		keyAnnotations: ["Inclusive quartiles, whiskers and individual outliers"]
	},
	{
		kind: "funnel",
		componentType: "reducto.funnel",
		name: "Funnel",
		rendering: "native-shapes",
		bestFor: "Compare volumes across successive stages.",
		keyAnnotations: ["Stages in input order, widths proportional to values"]
	},
	{
		kind: "treemap",
		componentType: "reducto.treemap",
		name: "Treemap",
		rendering: "native-shapes",
		bestFor: "Compare shares of a total by area.",
		keyAnnotations: ["Binary area partition with optional per-item colors"]
	},
	{
		kind: "symbol",
		componentType: "reducto.symbol",
		name: "Harvey Ball / Checkbox",
		rendering: "native-shapes",
		bestFor: "A rating or yes / no mark placed next to text, outside a table.",
		keyAnnotations: [
			"Harvey ball fill in quarters (0 to 1)",
			"Checkbox: tick, cross or empty",
			"Font Size sets the diameter; the frame never scales it"
		]
	}
];
// src/core/deck.ts
var MARGIN = 48;
var GUTTER = 32;
/** The slot boxes of a slide `w` by `h` points: 864×412 for the full slot on a 960×540 slide. */
function slotBoxes(w, h) {
	const half = (w - 96 - GUTTER) / 2;
	return {
		full: {
			left: MARGIN,
			top: 92,
			width: w - 96,
			height: h - 128
		},
		left: {
			left: MARGIN,
			top: 116,
			width: half,
			height: h - 152
		},
		right: {
			left: MARGIN + half + GUTTER,
			top: 116,
			width: half,
			height: h - 152
		}
	};
}
/** Handle for adding charts and callouts to a single consulting slide. */
var ChartSlide = class {
	#deck;
	#slide;
	#slideIndex;
	#style;
	constructor(deck, slide, slideIndex, style) {
		this.#deck = deck;
		this.#slide = slide;
		this.#slideIndex = slideIndex;
		this.#style = style;
	}
	get slide() {
		return this.#slide;
	}
	get index() {
		return this.#slideIndex;
	}
	async addChart(spec, opts = {}) {
		const slot = opts.slot ?? "full";
		const { slideWidth, slideHeight } = this.#deck.pageSetup;
		const base = slotBoxes(slideWidth, slideHeight)[slot];
		const hasTitle = Boolean(opts.chartTitle);
		const left = opts.left ?? base.left;
		const width = opts.width ?? base.width;
		const titleOffset = hasTitle ? 24 : 0;
		const top = opts.top ?? base.top + (slot === "full" ? titleOffset : 0);
		const height = opts.height ?? base.height - (slot === "full" ? titleOffset : 0);
		if (opts.chartTitle) {
			const titleY = top - 24;
			addLabel(this.#slide, opts.chartTitle, {
				left,
				top: titleY,
				width,
				height: 18
			}, {
				size: 11,
				color: "#0F172A",
				bold: true,
				align: "Center",
				valign: "Bottom"
			});
			const rule = this.#slide.shapes.addLine("Straight", {
				left,
				top: titleY + 20,
				width,
				height: 0
			});
			rule.lineFormat.color = "#334155";
			rule.lineFormat.weight = .75;
		}
		return insertChart(this.#deck, spec, {
			slide: this.#slideIndex,
			left,
			top,
			width,
			height,
			id: opts.id,
			palette: this.#style.palette,
			locale: this.#style.locale,
			grouping: this.#style.grouping,
			grouped: opts.grouped
		});
	}
	addStackedColumn(state, opts) {
		return this.addChart({
			kind: "stackedColumn",
			state
		}, opts);
	}
	addWaterfall(state, opts) {
		return this.addChart({
			kind: "waterfall",
			state
		}, opts);
	}
	addMekko(state, opts) {
		return this.addChart({
			kind: "mekko",
			state
		}, opts);
	}
	addGantt(state, opts) {
		return this.addChart({
			kind: "gantt",
			state
		}, opts);
	}
	addTornado(state, opts) {
		return this.addChart({
			kind: "tornado",
			state
		}, opts);
	}
	addBubbleMatrix(state, opts) {
		return this.addChart({
			kind: "bubble",
			state
		}, opts);
	}
	addSankey(state, opts) {
		return this.addChart({
			kind: "sankey",
			state
		}, opts);
	}
	addTable(state, opts) {
		return this.addChart({
			kind: "table",
			state
		}, opts);
	}
	/** A logo wall: a placeholder box per company, named after it, in groups; a person swaps real logos in later. */
	addLogoWall(state, opts) {
		return this.addChart({
			kind: "logoWall",
			state
		}, opts);
	}
	/** An agenda element; give every copy the same `chapters` and `agendaId`, and set `current` per slide. */
	addAgenda(state, opts) {
		return this.addChart({
			kind: "agenda",
			state
		}, opts);
	}
	/** A process flow: a pentagon and chevrons over rows of text boxes, with optional group bars. */
	addProcessFlow(state, opts) {
		return this.addChart({
			kind: "processFlow",
			state
		}, opts);
	}
	/**
	* A universal connector between a point of each of two elements on this slide. `connectPoints` lists
	* an element's points: segment corners and column bases on column charts, slice edges on pies, and box points on all.
	*/
	async addConnector(from, to, style = {}) {
		const g = connectorBox(this.#endOf(from), this.#endOf(to));
		const state = {
			...DEFAULT_CONNECTOR,
			...style,
			from: {
				element: from.element.id,
				point: from.point
			},
			to: {
				element: to.element.id,
				point: to.point
			},
			widthPt: g.widthPt,
			heightPt: g.heightPt,
			a: g.a,
			b: g.b
		};
		const info = await insertComponent(this.#deck, connectorComponent, state, {
			slide: this.#slideIndex,
			left: g.left,
			top: g.top
		});
		const box = {
			left: g.left,
			top: g.top,
			width: g.widthPt,
			height: g.heightPt
		};
		return {
			id: info.id,
			type: info.type,
			slide: info.slide,
			state,
			box,
			component: info
		};
	}
	#endOf({ element, point }) {
		const name = `${element.type}:${element.id}`;
		if (!element.component) throw new Error(`${name} is not a component; add it with grouped: true.`);
		if (element.slide !== this.#slideIndex) throw new Error(`${name} is not on this slide.`);
		const p = connectPoints(element.type, element.state).find((x) => x.id === point);
		if (!p) throw new Error(`connector point "${point}" is not on ${name}.`);
		const { box } = element;
		const size = element.state;
		return {
			x: box.left + p.x * (size.widthPt ? box.width / size.widthPt : 1),
			y: box.top + p.y * (size.heightPt ? box.height / size.heightPt : 1)
		};
	}
	/** A pie, or a doughnut when `holePct` is above 0. */
	addPie(state, opts) {
		return this.addChart({
			kind: "pie",
			state
		}, opts);
	}
	/** A standalone Harvey ball or checkbox at `left`, `top`; `size` is its diameter or side (default 14.75pt). */
	addSymbol(state, opts) {
		const size = opts.size ?? SYMBOL_SIZE[state.kind];
		return this.addChart({
			kind: "symbol",
			state: {
				sizePt: size,
				...state
			}
		}, {
			left: opts.left,
			top: opts.top,
			width: size,
			height: size,
			id: opts.id
		});
	}
};
/** High-level fluent builder for agents generating corporate consulting presentations. */
var ChartDeck = class ChartDeck {
	#deck;
	#style;
	/** A blank deck paints white slides; a template keeps its masters' backgrounds. */
	#paintBackground;
	constructor(deck, opts, paintBackground) {
		this.#deck = deck;
		this.#style = {
			palette: opts.palette ?? "navy",
			locale: opts.locale,
			grouping: opts.grouping,
			titleFont: opts.titleFont ?? "Georgia",
			brand: opts.brand
		};
		this.#paintBackground = paintBackground;
	}
	/** A deck on PowerPoint's default 16:9 Office Theme. */
	static async create(opts = {}) {
		return new ChartDeck(await PowerPointPresentation.create(), opts, true);
	}
	/** A deck that adds its slides to `deck`, such as a client template, at its slide size. */
	static from(deck, opts = {}) {
		return new ChartDeck(deck, opts, false);
	}
	/** A deck that adds its slides to the .pptx or .potx `bytes`. */
	static async fromBytes(bytes, opts = {}) {
		return ChartDeck.from(await PowerPointPresentation.fromBytes(bytes), opts);
	}
	get presentation() {
		return this.#deck;
	}
	addSlide(chrome) {
		const layouts = this.#deck.slideMasters.items[0]?.layouts.items ?? [];
		const name = chrome.layout ?? "Blank";
		const layout = layouts.find((l) => l.name === name);
		if (chrome.layout && !layout) throw new Error(`no slide layout "${name}"`);
		const slide = layout ? this.#deck.slides.add({ layoutId: layout.id }) : this.#deck.slides.add();
		if (this.#paintBackground) slide.background.fill.setSolidFill({ color: "#FFFFFF" });
		const slideIndex = this.#deck.slides.items.length - 1;
		drawChrome(slide, slideIndex, chrome, this.#style, this.#deck.pageSetup);
		const style = { ...this.#style };
		if (chrome.locale) style.locale = chrome.locale;
		if (chrome.grouping !== void 0) style.grouping = chrome.grouping;
		return new ChartSlide(this.#deck, slide, slideIndex, style);
	}
	/**
	* Insert Agenda: a table-of-contents slide, then one slide per top-level chapter with its agenda
	* highlighting that chapter; every copy shares one \`agendaId\`, so \`updateAgenda\` keeps them in step.
	*/
	async addAgendaSlides(chapters, opts = {}) {
		const agendaId = opts.agendaId ?? `agenda-${Date.now().toString(36)}`;
		const currents = [...opts.toc === false ? [] : [null], ...chapters.filter((c) => c.level === 0).map((c) => c.title)];
		const out = [];
		for (const current of currents) {
			const s = this.addSlide({
				title: opts.title ?? current ?? "Agenda",
				layout: opts.layout
			});
			await s.addAgenda({
				...opts.state,
				chapters,
				current,
				agendaId
			});
			out.push(s);
		}
		return out;
	}
	toBytes() {
		return this.#deck.toBytes();
	}
};
/** Kicker, action title, subtitle and the footer's brand, source and page number. */
function drawChrome(slide, slideIndex, chrome, style, page) {
	const width = page.slideWidth - 96;
	const footerTop = page.slideHeight - 26;
	let titleTop = 22;
	if (chrome.kicker) {
		const kickerBox = slide.shapes.addGeometricShape("Rectangle", {
			left: MARGIN,
			top: 12,
			width: Math.max(76, lineWidth(chrome.kicker, {
				size: 8,
				bold: true
			}) + 18),
			height: 15
		});
		kickerBox.fill.setSolidColor("#0F172A");
		kickerBox.lineFormat.visible = false;
		const tf = kickerBox.textFrame;
		tf.leftMargin = 6;
		tf.rightMargin = 6;
		tf.topMargin = 0;
		tf.bottomMargin = 0;
		tf.verticalAlignment = "Middle";
		tf.textRange.text = chrome.kicker;
		tf.textRange.paragraphFormat.horizontalAlignment = "Center";
		Object.assign(tf.textRange.font, {
			name: THEME_FONT,
			size: 8,
			bold: true,
			color: "#FFFFFF"
		});
		titleTop = 31;
	}
	addLabel(slide, chrome.title, {
		left: MARGIN,
		top: titleTop,
		width,
		height: 34
	}, {
		size: 20,
		color: "#0F172A",
		font: style.titleFont,
		align: "Left",
		valign: "Top"
	});
	if (chrome.subtitle) addLabel(slide, chrome.subtitle, {
		left: MARGIN,
		top: titleTop + 34,
		width,
		height: 18
	}, {
		size: 10.5,
		color: PALETTES[style.palette].total,
		bold: true,
		align: "Left",
		valign: "Top"
	});
	const brand = chrome.brand ?? style.brand;
	const muted = "#64748B";
	if (brand) addLabel(slide, brand, {
		left: MARGIN,
		top: footerTop,
		width: 140,
		height: 14
	}, {
		size: 7.5,
		color: muted,
		bold: true,
		align: "Left"
	});
	if (chrome.source) addLabel(slide, chrome.source, {
		left: brand ? 196 : MARGIN,
		top: footerTop,
		width: width - 214,
		height: 14
	}, {
		size: 7.5,
		color: muted,
		align: "Left"
	});
	addLabel(slide, String(slideIndex + 1), {
		left: page.slideWidth - MARGIN - 36,
		top: footerTop,
		width: 36,
		height: 14
	}, {
		size: 8,
		color: muted,
		bold: true,
		align: "Right"
	});
}
/** A borderless text box with no insets, for slide chrome. */
function addLabel(slide, text, box, opts) {
	const tb = slide.shapes.addTextBox(text, box);
	tb.fill.clear();
	tb.lineFormat.visible = false;
	const tf = tb.textFrame;
	tf.leftMargin = tf.rightMargin = tf.topMargin = tf.bottomMargin = 0;
	tf.wordWrap = /\s/.test(text.trim());
	tf.verticalAlignment = opts.valign ?? "Middle";
	tf.textRange.paragraphFormat.horizontalAlignment = opts.align ?? "Center";
	Object.assign(tf.textRange.font, {
		name: opts.font ?? "+mn-lt",
		size: opts.size,
		color: opts.color,
		bold: opts.bold ?? false
	});
	return tb;
}
// src/core/plot.ts
/** Each series can read the plot's rows, or bind its own rows and join by category. */
function seriesBuilder(kind, defaults = {}) {
	function build(input, options = {}) {
		if (typeof input === "string") return {
			...defaults,
			...options,
			kind,
			y: input
		};
		const { x = "x", y = "y", ...style } = options;
		return {
			kind: "bound",
			type: kind,
			values: input.map((row, i) => {
				const fields = row;
				return {
					x: category(fields[x], x, i),
					y: numberAt(fields[y], y, i)
				};
			}),
			field: y,
			style: {
				...defaults,
				...style
			}
		};
	}
	return build;
}
var bars = seriesBuilder("bars");
var area = seriesBuilder("area");
var line = seriesBuilder("line");
var points = seriesBuilder("line", {
	marker: "circle",
	lineStyle: "none"
});
var netLine = (y, options = {}) => ({
	kind: "net",
	y,
	...options
});
var tableRow = (y, options = {}) => ({
	kind: "table",
	y,
	...options
});
var averageLine = (spec = {}) => ({
	kind: "average",
	spec
});
var callout = (category, series, text, color) => ({
	kind: "callout",
	spec: {
		category: String(category),
		series,
		text,
		color
	}
});
var interval = (from, to, style = {}) => ({
	...style,
	kind: "interval",
	from,
	to
});
var referenceLine = (value, style = {}) => ({
	kind: "reference",
	spec: {
		...style,
		value
	}
});
var differenceArrow = (from, to, mode = "delta") => ({
	kind: "difference",
	spec: {
		from: String(from),
		to: String(to),
		mode
	}
});
var cagrArrow = (from, to, style = {}) => ({
	kind: "cagr",
	spec: {
		...style,
		from: String(from),
		to: String(to)
	}
});
function category(value, field, i) {
	if ((typeof value !== "string" || !value.trim()) && !Number.isFinite(value)) throw new Error(`Invalid category ${field} at row ${i + 1}`);
	return String(value);
}
function numberAt(value, field, i) {
	if (value === null || typeof value === "number" && Number.isFinite(value)) return value;
	throw new Error(`Expected a number or null for ${field} at row ${i + 1}`);
}
function checked(spec) {
	const result = validateChartSpec(spec);
	if (!result.ok) throw new Error(result.errors.join("\n"));
	return spec;
}
/** Compose annotations before measurement, so the chart can reserve space and place labels together. */
function annotate(chart, ...annotations) {
	const result = structuredClone(chart);
	for (const a of annotations) if (a.kind === "average") {
		if (result.kind !== "stackedColumn") throw new Error("Use averageLine on a Cartesian plot");
		(result.state.averageLines ??= []).push(a.spec);
	} else if (a.kind === "reference") {
		if (result.kind === "waterfall" && (a.spec.axis || a.spec.extend !== void 0 || result.state.valueLine)) throw new Error("Waterfalls support one reference line on the existing scale");
		if (result.kind === "stackedColumn" && result.state.valueLine) (result.state.referenceLines ??= []).push(a.spec);
		else result.state.valueLine = a.spec;
	} else if (a.kind === "callout") {
		if (result.kind !== "stackedColumn") throw new Error("Callouts require a Cartesian series");
		(result.state.callouts ??= []).push(a.spec);
	} else if (a.kind === "cagr") (result.state.cagrArrows ??= []).push(a.spec);
	else if (result.kind === "waterfall") (result.state.arrows ??= []).push(a.spec);
	else {
		if (result.state.area || !result.state.series.some((s) => !s.type || s.type === "column")) throw new Error("Difference arrows require bars or a waterfall");
		(result.state.diffArrows ??= []).push(a.spec);
	}
	return checked(result);
}
function plot(input) {
	const { data, x, layers, palette = "navy", ...options } = input;
	const annotations = [];
	const custom = [];
	const series = [];
	const endpoints = /* @__PURE__ */ new Map();
	for (const layer of layers) if (layer.kind === "line") endpoints.set(layer.y, layer.name ?? layer.y);
	const errorBars = [];
	if (!Object.hasOwn(PALETTES, palette)) throw new Error(`Unknown palette: ${palette}`);
	const colors = PALETTES[palette].series;
	const color = () => colors[series.length % colors.length];
	const categories = /* @__PURE__ */ new Set();
	const shared = data?.map((row, i) => category(row[x], x, i)) ?? [];
	const joined = layers.some((l) => l.kind === "bound");
	if (joined && new Set(shared).size !== shared.length) throw new Error("Joining series requires unique categories");
	shared.forEach((c) => categories.add(c));
	const sources = [];
	const read = (field) => {
		if (!data) throw new Error(`No shared data for field "${field}"`);
		const values = data.map((row, i) => numberAt(row[field], field, i));
		return (_label, i) => values[i] ?? null;
	};
	let hasBars = false, hasAreas = false;
	function add(kind, field, style, source) {
		hasBars ||= kind === "bars";
		hasAreas ||= kind === "area";
		sources.push(source);
		series.push({
			...style,
			name: style.name ?? field,
			color: style.color ?? color(),
			type: kind === "line" ? "line" : "column"
		});
	}
	for (const l of layers) switch (l.kind) {
		case "custom":
			custom.push(l);
			break;
		case "bound": {
			const byCategory = /* @__PURE__ */ new Map();
			for (const { x, y } of l.values) {
				const label = String(x);
				if (byCategory.has(label)) throw new Error(`Duplicate category "${label}" in ${l.style.name ?? l.field}`);
				categories.add(label);
				byCategory.set(label, y);
			}
			const base = l.field === "y" ? l.style.lineStyle === "none" ? "Points" : l.type[0].toUpperCase() + l.type.slice(1) : l.field;
			let name = base;
			for (let i = 2; series.some((s) => s.name === name); i++) name = base + " " + i;
			add(l.type, name, l.style, (label) => byCategory.get(label) ?? null);
			break;
		}
		case "bars":
		case "area":
		case "line": {
			const { kind, y, ...style } = l;
			add(kind, y, style, read(y));
			break;
		}
		case "net":
		case "table": {
			const { kind, y, ...style } = l;
			sources.push(read(y));
			series.push({
				...style,
				type: kind,
				name: style.name ?? y,
				color: style.color ?? color()
			});
			break;
		}
		case "interval": {
			const { from, to, weight } = l;
			if (from === to || weight !== void 0 && !(weight > 0)) throw new Error("Intervals need distinct fields and positive weight");
			const fill = l.color ?? color();
			const linked = endpoints.has(from) && endpoints.has(to);
			for (const field of [from, to]) {
				if (endpoints.has(field)) continue;
				add("line", field, {
					color: fill,
					lineStyle: "none",
					labels: "all"
				}, read(field));
				endpoints.set(field, field);
			}
			errorBars.push({
				from: endpoints.get(from),
				to: endpoints.get(to),
				weight,
				color: fill,
				caps: l.caps ?? (linked && !weight ? false : void 0)
			});
			break;
		}
		case "average":
		case "callout":
		case "difference":
		case "cagr":
		case "reference":
			annotations.push(l);
			break;
		default: throw new Error("Unknown plot layer");
	}
	if (!series.some((s) => s.type !== "table")) throw new Error("Include at least one plotted series");
	if (hasAreas && series.some((s) => s.type === "table" || s.type === "net")) throw new Error("Net lines and table rows require columns");
	if (options.orientation === "bar" && series.some((s) => s.type === "table")) throw new Error("Table rows require a vertical plot");
	if (hasAreas && (options.orientation === "bar" || options.layout === "clustered" || hasBars)) throw new Error("Areas require vertical stacked or 100% layout without bars");
	const rows = (joined ? [...categories] : shared).map((label, i) => ({
		label,
		values: sources.map((get) => get(label, i))
	}));
	const spec = annotate({
		kind: "stackedColumn",
		state: {
			...options,
			series,
			columns: rows,
			errorBars,
			area: hasAreas
		}
	}, ...annotations);
	return custom.length ? {
		kind: "composition",
		spec,
		layers: custom
	} : spec;
}
// src/core/svg.ts
var escapeXml = (s) => s.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, "").replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll("\"", "&quot;");
var paint = (s) => !s ? "none" : /^#?[0-9a-f]{3}(?:[0-9a-f]{3})?$/i.test(s) ? "#" + s.replace(/^#/, "") : /^[a-z]+$/i.test(s) ? s : "none";
var xy = ({ x, y }) => `${x},${y}`;
var stroke = (s) => !s ? "" : ` stroke="${paint(s.color)}" stroke-width="${s.weight}"` + (s.dash ? ` stroke-dasharray="${s.dash === "longDash" ? "8 4" : "4 3"}"` : "");
var rotate = (r, angle) => !angle ? "" : ` transform="rotate(${angle} ${r.left + r.width / 2} ${r.top + r.height / 2})"`;
function wedge(c, r, inner, start, end) {
	const at = (a, radius) => xy({
		x: c.x + Math.sin(a) * radius,
		y: c.y - Math.cos(a) * radius
	});
	const arc = (radius, a, b, sweep) => [(a + b) / 2, b].map((t) => `A${radius} ${radius} 0 0 ${sweep} ${at(t, radius)}`).join("");
	const back = inner ? at(end, inner) + arc(inner, end, start, 0) : xy(c);
	return `d="M${at(start, r)}${arc(r, start, end, 1)}L${back}Z"`;
}
function pie(p, box) {
	const pull = (p.pulled?.percent ?? 0) / 100;
	const r = box.width / (2 * (1 + pull));
	return sectors(p.slices, p.firstAngle).map(({ data, startAngle, endAngle }, i) => {
		if (data.value <= 0) return "";
		const mid = (startAngle + endAngle) / 2;
		const d = i === p.pulled?.index ? r * pull : 0;
		const c = {
			x: box.left + box.width / 2 + d * Math.sin(mid),
			y: box.top + box.height / 2 - d * Math.cos(mid)
		};
		return `<path fill="${paint(data.color)}" ${wedge(c, r, r * p.hole / 100, startAngle, endAngle)}/>`;
	}).join("");
}
function rectangle(m) {
	const { left: x, top: y, width: w, height: h } = m.rect;
	const cx = x + w / 2, cy = y + h / 2;
	const style = `fill="${paint(m.fill)}"${stroke(m.stroke)}${rotate(m.rect, m.rotation)}`;
	const tip = Math.min(w / 2, h / 2);
	switch (m.preset) {
		case "Ellipse": return `<ellipse cx="${cx}" cy="${cy}" rx="${w / 2}" ry="${h / 2}" ${style}/>`;
		case "Pie": {
			const [a = 270, b = 0] = m.adjustments ?? [];
			const start = (a + 90) * Math.PI / 180;
			return `<g ${style}><path ${wedge({
				x: cx,
				y: cy
			}, w / 2, 0, start, start + (b - a + 360) % 360 * Math.PI / 180)}/></g>`;
		}
		case "Triangle": return `<path d="M${cx} ${y}L${x + w} ${y + h}H${x}Z" ${style}/>`;
		case "LeftArrow": return `<path d="M${x} ${cy}L${x + w} ${y}V${y + h}Z" ${style}/>`;
		case "RightBracket":
		case "RightBrace": return `<path d="M${x} ${y}h${w}v${h}h${-w}" ${style}/>`;
		case "RightArrow":
		case "Chevron":
		case "HomePlate": return `<path d="M${x} ${y}H${x + w - tip}L${x + w} ${cy}L${x + w - tip} ${y + h}H${x}L${x + (m.preset === "Chevron" ? tip : 0)} ${cy}Z" ${style}/>`;
		default: return `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${m.preset === "RoundRectangle" ? tip : 0}" ${style}/>`;
	}
}
function draw(m) {
	switch (m.kind) {
		case "group": return m.marks.map(draw).join("");
		case "native": return m.chart.type === "pie" ? pie(m.chart, m.plot) : m.drawn.map(draw).join("");
		case "rect": return rectangle(m);
		case "disc": return `<circle cx="${m.disc.x}" cy="${m.disc.y}" r="${m.disc.r}" fill="${paint(m.fill)}"${stroke(m.stroke)}/>`;
		case "line": {
			const [a, b] = m.seg;
			const path = `<path d="M${xy(a)}L${xy(b)}"${stroke(m.stroke)}/>`;
			if (!m.stroke.arrow) return path;
			const angle = Math.atan2(b.y - a.y, b.x - a.x) * 180 / Math.PI;
			return path + `<path transform="translate(${xy(b)}) rotate(${angle}) scale(${m.stroke.weight})" d="M0 0L-5 2V-2Z" fill="${paint(m.stroke.color)}"/>`;
		}
		case "path": return `<${m.fill ? "polygon" : "polyline"} points="${m.points.map(xy).join(" ")}" fill="${paint(m.fill)}" fill-opacity="${m.opacity ?? 1}"${stroke(m.stroke)}/>`;
		case "marker": {
			const r = m.size / 2;
			const shape = {
				circle: `<circle r="${r}"/>`,
				square: `<rect x="${-r}" y="${-r}" width="${m.size}" height="${m.size}"/>`,
				triangle: `<path d="M0 ${-r}L${r} ${r}H${-r}Z"/>`,
				diamond: `<path d="M0 ${-r}L${r} 0L0 ${r}L${-r} 0Z"/>`
			}[m.shape];
			return `<g transform="translate(${xy(m.at)})" fill="${paint(m.color)}">${shape}</g>`;
		}
		case "text": {
			const { box, style } = m;
			const [anchor, fraction] = style.align === "left" ? ["start", 0] : style.align === "right" ? ["end", 1] : ["middle", .5];
			const lines = m.lines.map((s, i) => {
				const content = m.runs?.[i]?.map((r) => r.bold ? `<tspan font-weight="bold">${escapeXml(r.text)}</tspan>` : escapeXml(r.text)).join("") ?? escapeXml(s);
				return `<tspan x="${box.left + box.width * fraction}" y="${box.top + (i + .5) * lineHeight(style.size)}">${content}</tspan>`;
			});
			return `<text text-anchor="${anchor}" dominant-baseline="central" font-size="${style.size}" font-weight="${style.bold ? "bold" : "normal"}" fill="${paint(style.color)}"${rotate(box, m.rotation)}>${lines.join("")}</text>`;
		}
	}
}
/** Standalone vector preview. Native Office shapes are approximated using scene geometry. */
function renderSvg(scene) {
	return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${scene.width} ${scene.height}" width="${scene.width}" height="${scene.height}" font-family="Aptos, Arial, sans-serif" xml:space="preserve">${scene.marks.map(draw).join("")}</svg>`;
}
// src/core/recipes.ts
function builder(kind) {
	return (state) => {
		const chart = {
			kind,
			state
		};
		const result = validateChartSpec(chart);
		if (!result.ok) throw new Error(result.errors.join("\n"));
		return chart;
	};
}
var heatmap = builder("heatmap");
var bump = builder("bump");
var boxPlot = builder("boxPlot");
var funnel = builder("funnel");
var treemap = builder("treemap");
var smallMultiples = builder("smallMultiples");
function dumbbell({ data, names = ["Before", "After"], colors, ...format }) {
	return plot({
		...format,
		data,
		x: "label",
		orientation: "bar",
		valueAxis: true,
		legendPosition: "bottom",
		layers: [
			interval("before", "after", {
				color: "#88968F",
				caps: false
			}),
			points("before", {
				name: names[0],
				color: colors?.[0]
			}),
			points("after", {
				name: names[1],
				color: colors?.[1]
			})
		]
	});
}
function slopegraph({ data, names = ["Before", "After"], ...format }) {
	if (names[0] === names[1]) throw new Error("Slopegraph endpoints need distinct names");
	return plot({
		...format,
		valueAxis: false,
		legendPosition: "series",
		layers: data.map((r) => line([{
			x: names[0],
			y: r.before
		}, {
			x: names[1],
			y: r.after
		}], {
			name: r.label,
			color: r.color,
			marker: "circle",
			labels: "all"
		}))
	});
}
function pareto({ data, colors, ...format }) {
	const total = data.reduce((a, b) => a + b.value, 0);
	if (!Number.isFinite(total) || total <= 0 || data.some((r) => r.value < 0)) throw new Error("Pareto requires nonnegative values with a positive sum");
	let running = 0;
	const rows = [...data].sort((a, b) => b.value - a.value).map((r) => ({
		...r,
		cumulative: (running += r.value) / total * 100
	}));
	return plot({
		...format,
		data: rows,
		x: "label",
		secondaryAxisMin: 0,
		secondaryAxisMax: 100,
		secondaryUnit: {
			suffix: "%",
			decimals: 0
		},
		valueAxis: true,
		legendPosition: "bottom",
		showTotals: false,
		layers: [bars("value", {
			name: "Value",
			color: colors?.[0]
		}), line("cumulative", {
			name: "Cumulative",
			axis: "secondary",
			marker: "circle",
			color: colors?.[1]
		})]
	});
}
// src/core/analytics-samples.ts
var matrix = () => ({
	widthPt: 620,
	heightPt: 320,
	columns: [
		"Q1",
		"Q2",
		"Q3",
		"Q4"
	],
	rows: [
		{
			label: "East",
			values: [
				12,
				17,
				19,
				24
			]
		},
		{
			label: "West",
			values: [
				20,
				16,
				21,
				16
			]
		},
		{
			label: "North",
			values: [
				15,
				13,
				14,
				20
			]
		}
	]
});
var DEFAULT_HEATMAP = matrix();
var DEFAULT_BUMP = matrix();
var DEFAULT_SMALL_MULTIPLES = matrix();
var DEFAULT_BOX_PLOT = {
	widthPt: 620,
	heightPt: 320,
	rows: [{
		label: "East",
		values: [
			4,
			6,
			7,
			8,
			9,
			10,
			19
		]
	}, {
		label: "West",
		values: [
			2,
			3,
			5,
			6,
			9,
			12,
			14
		]
	}]
};
var DEFAULT_FUNNEL = {
	widthPt: 620,
	heightPt: 320,
	items: [
		{
			label: "Leads",
			value: 500
		},
		{
			label: "Trials",
			value: 260
		},
		{
			label: "Orders",
			value: 120
		}
	]
};
var DEFAULT_TREEMAP = {
	widthPt: 620,
	heightPt: 320,
	items: [
		{
			label: "East",
			value: 40
		},
		{
			label: "West",
			value: 34
		},
		{
			label: "North",
			value: 26
		}
	]
};
export { CHART_CATALOG, CHART_COMPONENTS, ChartDeck, ChartLibrary, ChartSlide, DEFAULT_AGENDA, DEFAULT_AREA_100_CHART, DEFAULT_AREA_CHART, DEFAULT_BOX_PLOT, DEFAULT_BUBBLE_MATRIX, DEFAULT_BUMP, DEFAULT_CLUSTERED_COLUMN, DEFAULT_COMBO_CHART, DEFAULT_FOOTBALL_FIELD, DEFAULT_FUNNEL, DEFAULT_GANTT, DEFAULT_HARVEY_BALL, DEFAULT_HEATMAP, DEFAULT_LINE_CHART, DEFAULT_LOGO_WALL, DEFAULT_MEKKO, DEFAULT_PIE, DEFAULT_PROCESS_FLOW, DEFAULT_SANKEY, DEFAULT_SCATTER, DEFAULT_SMALL_MULTIPLES, DEFAULT_STACKED_BAR, DEFAULT_STACKED_COLUMN, DEFAULT_TABLE, DEFAULT_TICK_MATRIX, DEFAULT_TORNADO, DEFAULT_TREEMAP, DEFAULT_TRENDS_TABLE, DEFAULT_VALUE_CHAIN, DEFAULT_WATERFALL, GLYPHS, PALETTES, addIcon, addImage, addProcessArrows, addSmartShape, alignShapes, annotate, applyFields, applyScheme, area, averageLine, bars, boxPlot, boxStats, bubbleDrawOrder, bump, cagr, cagrArrow, callout, cellKey, chartSpecJsonSchema, compile, connectPoints, cycleSymbol, deleteGanttRow, differenceArrow, distributeShapes, dumbbell, emit as emitScene, fitScaleToData, fitToText, fittingFontSize, flipShape, funnel, groupShapes, heatmap, imageSize, insertChart, insertGanttRow, insertGlyph, interval, layer, line, moveGanttRow, netLine, orderShape, pareto, parseStyleFile, plot, points, readCharts, recolorSvg, referenceLine, renderSvg, resetScale, resolveAnchors, restoreLabel, rotateShape, roundFlexibly, roundTo, sameFontSize, sameScale, sameSize, sampleFree, saveSlides, setLabel, setLocale, setNumberFormat, setTableCell, slopegraph, smallMultiples, swapShapes, syncNativeEdits, tableRow, treemap, ungroupShape, updateAgenda, updateChart, validateChartSpec };
