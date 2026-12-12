import { dayIso, parseDay } from "./chart/scale.ts";
import type * as z from "zod";
import { isLocale } from "./chart/intl.ts";
import { badAnchors } from "./components/gantt-anchors.ts";
import type { GanttItem } from "./components/gantt.ts";
import type { LabelOverride } from "./components/labels.ts";
import type { NamedSeries } from "./components/shared.ts";
import { RATINGS, type TableState, ratingOf, resolveKind } from "./components/table.ts";
import { ChartSpec, SPEC_KINDS, type SpecKind, type SpecState } from "./spec.ts";

/** Errors stop the insert; warnings name a spec that renders but probably not as meant. */
export type ValidationResult =
  | { ok: true; warnings: string[] }
  | { ok: false; errors: string[]; warnings: string[] };

/** Rule results: true where a rule holds, else the error that says why. */
type Found = (string | true)[];
const failed = (found: Found) => found.filter((f): f is string => f !== true);
const list = (xs: readonly unknown[]) => xs.map((x) => JSON.stringify(x)).join(", ");
const show = (v: unknown) => (typeof v === "number" ? String(v) : JSON.stringify(v));
const isObj = (v: unknown): v is Record<string, unknown> =>
  typeof v === "object" && v !== null && !Array.isArray(v);

/** Edit distance, one row at a time. */
function distance(a: string, b: string): number {
  let row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const next = [i];
    for (let j = 1; j <= b.length; j++)
      next[j] = Math.min(
        row[j]! + 1,
        next[j - 1]! + 1,
        row[j - 1]! + Number(a[i - 1] !== b[j - 1]),
      );
    row = next;
  }
  return row[b.length]!;
}

/** The closest allowed name, as a hint after an unknown one. */
function didYouMean(name: string, allowed: readonly unknown[]): string {
  const best = allowed
    .map((a) => ({ a, d: distance(name.toLowerCase(), String(a).toLowerCase()) }))
    .sort((x, y) => x.d - y.d)[0];
  const near = best && best.d <= Math.max(2, Math.floor(name.length / 3));
  return near ? ` Did you mean "${String(best.a)}"?` : "";
}

/** A value outside a closed list: the list and the closest entry. */
const useOneOf = (value: unknown, allowed: readonly unknown[]) =>
  `use one of ${list(allowed)}.${didYouMean(String(value), allowed)}`;
const notOneOf = (value: unknown, allowed: readonly unknown[]) =>
  `is ${show(value)}; ${useOneOf(value, allowed)}`;

// The schemas' issues, worded after the field path: `validateChartSpec` puts the kind and the path in front.
type RawIssue = z.core.$ZodRawIssue;

function unionTail(iss: Extract<RawIssue, { code: "invalid_union" }>): string | undefined {
  const inst = iss.inst as z.core.$ZodDiscriminatedUnion | undefined;
  const key = inst?._zod.def.discriminator;
  if (key && isObj(iss.input)) {
    const values = inst._zod.def.options.flatMap((o) => [...(o._zod.propValues?.[key] ?? [])]);
    // The issue's path already ends at the discriminator.
    const value = iss.input[key];
    return value === undefined
      ? `is required; use one of ${list(values)}.`
      : notOneOf(value, values);
  }
  const flat = iss.errors.map((branch) => (branch.length === 1 ? branch[0]! : undefined));
  if (flat.some((b) => !b || b.path.length))
    return `is ${show(iss.input)}, which matches none of its forms.`;
  const forms = flat.map((b) =>
    b!.code === "invalid_value" ? list(b!.values) : b!.code === "invalid_type" ? b!.expected : "",
  );
  return `is ${show(iss.input)}; use ${forms.join(" or ")}.`;
}

function tail(iss: RawIssue): string | undefined {
  switch (iss.code) {
    case "unrecognized_keys": {
      const allowed = Object.keys(
        (iss.inst as z.core.$ZodObject | undefined)?._zod.def.shape ?? {},
      );
      return iss.keys.map((k) => `has no field "${k}".${didYouMean(k, allowed)}`).join("\n");
    }
    case "invalid_value":
      return notOneOf(iss.input, iss.values);
    case "invalid_type":
      return iss.input === undefined
        ? "is required."
        : `must be ${iss.expected === "number" ? "a finite number" : `of type ${iss.expected}`}, not ${show(iss.input)}.`;
    case "too_small":
      if (iss.origin === "array")
        return `needs at least ${iss.minimum} ${iss.minimum === 1 ? "entry" : "entries"}.`;
      return `must be ${iss.inclusive ? ">=" : ">"} ${iss.minimum}, not ${show(iss.input)}.`;
    case "too_big":
      return `must be ${iss.inclusive ? "<=" : "<"} ${iss.maximum}, not ${show(iss.input)}.`;
    case "invalid_format":
      return "must not be blank.";
    case "invalid_union":
      return unionTail(iss);
  }
}

/** The kind and a field path, naming a list entry by its name or label where it has one. */
function where(kind: string, path: PropertyKey[], state: unknown): string {
  let at = state;
  let out = kind;
  for (const seg of path) {
    const item = (at as Record<PropertyKey, unknown> | undefined)?.[seg];
    const named =
      isObj(item) && (item.name ?? item.label ?? item.task ?? item.title ?? item.header);
    if (typeof seg !== "number") out += ` ${String(seg)}`;
    else out += typeof named === "string" && named ? ` ${JSON.stringify(named)}` : `[${seg}]`;
    at = item;
  }
  return out;
}

function schemaErrors(spec: ChartSpec): string[] {
  const res = ChartSpec.safeParse(spec, { error: tail });
  if (res.success) return [];
  // Unknown fields first: a misspelt field explains the errors that follow it.
  const issues = res.error.issues.toSorted(
    (a, b) => Number(b.code === "unrecognized_keys") - Number(a.code === "unrecognized_keys"),
  );
  return issues.flatMap((iss) =>
    iss.message.split("\n").map((m) => `${where(spec.kind, iss.path.slice(1), spec.state)} ${m}`),
  );
}

// The checks a schema cannot state: names that refer to other entries, uniqueness, counts, dates and value rules.

/** A name that must match one of a list, such as an arrow's category. */
const ref = (at: string, name: unknown, have: readonly string[]): Found => [
  name === undefined ||
    have.includes(name as string) ||
    `${at} ${show(name)} is not one of ${list(have)}.${didYouMean(String(name), have)}`,
];

/** An arrow's two ends, each a category of the chart. */
const ends = (at: string, a: { from: string; to: string }, labels: string[]) => [
  ...ref(`${at}.from`, a.from, labels),
  ...ref(`${at}.to`, a.to, labels),
];

const unique = (names: string[]) => new Set(names).size === names.length;

/** Each label override names a category, and a series of the chart (or "total" where totals exist). */
const labelRefs = (kind: string, labels: LabelOverride[] = [], series: string[], cats: string[]) =>
  labels.flatMap((o, i) => [
    ...ref(`${kind} labels[${i}].category`, o.category, cats),
    ...ref(`${kind} labels[${i}].series`, o.series, series),
  ]);

const breakOk = (kind: string, brk: { from: number; to: number } | null | undefined) => [
  !brk || (brk.from >= 0 && brk.to > brk.from) || `${kind} valueBreak needs 0 <= from < to.`,
];

/** Series and their category columns: unique names, one value per series. */
function seriesColumns(
  kind: string,
  series: NamedSeries[],
  cols: { label: string; values?: unknown[] }[],
): Found {
  return [
    unique(series.map((s) => s.name)) || `${kind} series names must be unique.`,
    ...cols.map(({ label, values }) => {
      const n = values?.length ?? series.length;
      return (
        n === series.length ||
        `${kind} column "${label}" has ${n} values for ${series.length} series.`
      );
    }),
  ];
}

function dupLabels(kind: string, columns: { label: string }[]): Found {
  const labels = columns.map((c) => c.label);
  const dups = new Set(labels.filter((l, i) => labels.indexOf(l) !== i));
  return [...dups].map((l) => `${kind} category "${l}" appears twice; arrows find only the first.`);
}

const SPREAD_HINT =
  "A spread DEFAULT_* sample brings its own arrows: set cagrArrows and diffArrows to [] or to your categories.";

const dateOk = (d: unknown): d is string => typeof d === "string" && !Number.isNaN(Date.parse(d));
/** Two dates in order, `b` after `a` (or on it, with `same`); not checked where either is no date. */
function inOrder(a: unknown, b: unknown, same = false): boolean {
  if (!dateOk(a) || !dateOk(b)) return true;
  const d = Date.parse(b) - Date.parse(a);
  return d > 0 || (same && d === 0);
}
/** An optional date field: absent, or a date `Date.parse` reads. */
const date = (at: string, d: string | undefined) => [
  d === undefined || dateOk(d) || `${at} "${d}" is not a date.`,
];

function ganttItem(r: GanttItem, at: string, task: string): Found {
  const { start, end } = r;
  return [
    r.kind === "none" || dateOk(start) || `Invalid start date "${start}" on task "${task}".`,
    end === undefined || dateOk(end) || `Invalid end date "${end}" on task "${task}".`,
    inOrder(start, end, true) || `${at} ends before it starts.`,
  ];
}

function ganttToday({ rangeStart: start, rangeEnd: end, today }: SpecState<"gantt">): Found {
  if (!dateOk(today) || !dateOk(start) || !dateOk(end)) return [];
  const t = Date.parse(today);
  return [
    (t >= Date.parse(start) && t <= Date.parse(end)) ||
      `gantt today "${today}" is outside the range, so no today line is drawn.`,
  ];
}

function matrixChecks(st: { rows: { values: number[]; label: string }[]; columns: string[] }): Found {
  return st.rows.map((r) => r.values.length === st.columns.length || "Expected one value per column in " + r.label);
}

/** Each kind's rules. */
const CHECKS: { [K in SpecKind]: (state: SpecState<K>) => Found } = {
  stackedColumn(st) {
    const labels = st.columns.map((c) => c.label);
    const names = st.series.map((s) => s.name);
    const arrow = (at: string, a: { from: string; to: string; series?: string }) => [
      ...ends(`stackedColumn ${at}`, a, labels),
      ...ref(`stackedColumn ${at}.series`, a.series, names),
    ];
    const arrows = failed([
      ...(st.cagrArrows ?? []).flatMap((a, i) => arrow(`cagrArrows[${i}]`, a)),
      ...(st.diffArrows ?? []).flatMap((a, i) => arrow(`diffArrows[${i}]`, a)),
    ]);
    return [
      ...seriesColumns("stackedColumn", st.series, st.columns),
      !st.dateAxis ||
        ((!st.categoryOrder || st.categoryOrder === "sheet") &&
          !st.area &&
          st.orientation !== "bar" &&
          st.series.every((s) => s.type === "line") &&
          labels.length >= 2 &&
          labels.every(
            (l, i) => Number.isFinite(parseDay(l)) && dayIso(parseDay(l)) === l && (!i || l > labels[i - 1]!),
          )) ||
        "dateAxis requires a vertical line chart with at least two strictly increasing YYYY-MM-DD dates.",
      ...(st.averageLines ?? []).flatMap((a) =>
        [
          !a.weightBy ||
            (st.columns.every((c) => (c.values[names.indexOf(a.weightBy!)] ?? 0) >= 0) &&
              st.columns.some((c) => (c.values[names.indexOf(a.weightBy!)] ?? 0) > 0)),
          a.series ? names.includes(a.series) : st.series.some((s) => !s.type || s.type === "column"),
          !a.weightBy || names.includes(a.weightBy),
        ].every(Boolean)
          ? []
          : ["An average needs a known series (or column totals) and valid weights."],
      ),
      ...breakOk("stackedColumn", st.valueBreak),
      st.secondaryAxisMin === undefined ||
        st.secondaryAxisMax === undefined ||
        st.secondaryAxisMin < st.secondaryAxisMax ||
        "stackedColumn secondaryAxisMin must be below secondaryAxisMax.",
      ...arrows,
      ...(arrows.length ? [SPREAD_HINT] : []),
      ...(st.errorBars ?? [])
        .filter((b) => ![b.from, b.to].every((n) => names.includes(n)))
        .map((b) => `stackedColumn errorBars ${b.from}→${b.to} must name two series.`),
      ...(st.categoryBreaks ?? []).flatMap((b) => ref("stackedColumn categoryBreaks", b, labels)),
      ...labelRefs("stackedColumn", st.labels, [...names, "total"], labels),
    ];
  },
  waterfall(st) {
    const labels = st.columns.map((c) => c.label);
    const names = st.series.map((s) => s.name);
    const steps = st.columns.flatMap((c) => (c.kind === "step" ? [c] : []));
    return [
      ...seriesColumns("waterfall", st.series, steps),
      !st.reverseRows || st.orientation === "bar" || "reverseRows requires horizontal bars.",
      ...breakOk("waterfall", st.valueBreak),
      st.orientation !== "bar" ||
        !(
          st.cagrArrows?.length ||
          st.valueBreak ||
          st.categoryBreaks?.length ||
          st.seriesLabels ||
          st.labels?.length
        ) ||
        "Horizontal waterfalls support difference arrows and reference lines. Use vertical columns for CAGR, axis breaks and label overrides.",
      ...(st.arrows ?? []).flatMap((a, i) => ends(`waterfall arrows[${i}]`, a, labels)),
      ...(st.cagrArrows ?? []).flatMap((a, i) => ends(`waterfall cagrArrows[${i}]`, a, labels)),
      ...labelRefs("waterfall", st.labels, names, labels),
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
      ...(o?.columns ?? [])
        .filter((c) => !Number.isInteger(c) || c < 0 || c >= n)
        .map((c) => `mekko other column ${c} is not a column index (0 to ${n - 1}).`),
      !o || Boolean(o.series?.length) || o.cutoff !== undefined || "mekko other needs series to move or a cutoff.",
    ];
  },
  gantt(st) {
    const { rangeStart: start, rangeEnd: end } = st;
    const tasks = st.rows.map((r) => r.task);
    const at = (t: string) => tasks.indexOf(t);
    const bracket = (b: { from: string; to: string }, i: number) => [
      ...ends(`gantt ownerBrackets[${i}]`, b, tasks),
      at(b.to) >= at(b.from) ||
        `gantt ownerBrackets[${i}]: its upper row ("${b.from}") comes after its lower row ("${b.to}").`,
      !st.rows.some((r, k) => r.separator && k >= at(b.from) && k < at(b.to)) ||
        `gantt ownerBrackets[${i}] crosses a separator, which stops a label span.`,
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
      ...date("gantt today", st.today || undefined),
      ...(st.shading ?? []).flatMap((s, i) => [s.start, s.end].flatMap((d) => date(`gantt shading[${i}] date`, d))),
      ...(st.dateLines ?? []).flatMap((l, i) => date(`gantt dateLines[${i}].date`, l.date)),
      ...(st.ownerBrackets ?? []).flatMap(bracket),
      ...badAnchors(st.rows).map(
        (b) => `gantt ${b} names no item: use "row:N:K|start" or "|end", or a task name only one row has.`,
      ),
    ];
  },
  tornado: () => [],
  bubble(st) {
    const groups = st.groups?.map((g) => g.name);
    const labels = st.points.map((p) => p.label);
    const { yMin, yMax, xMin, xMax, yBreak } = st;
    const group = (at: string, name: string | undefined) => (groups ? ref(at, name, groups) : []);
    return [
      yMin === undefined || yMax === undefined || yMin < yMax || "bubble yMin must be below yMax.",
      xMin === undefined || xMax === undefined || xMin < xMax || "bubble xMin must be below xMax.",
      !st.xLog || xMin === undefined || xMin > 0 || "bubble xMin must be above 0 on a log x axis.",
      !yBreak || yBreak.from < yBreak.to || "bubble yBreak from must be below to.",
      !yBreak || !st.yLog || "bubble yBreak needs a linear value axis; a log axis has no break.",
      ...st.points.flatMap((pt) => {
        const at = `bubble point "${pt.label}"`;
        return [
          st.kind === "scatter" ||
            (pt.size !== undefined && pt.size > 0) ||
            `Bubble "${pt.label}" needs a size above 0: a bubble chart scales its area by size (only kind "scatter" leaves size out).`,
          !st.xLog || pt.x > 0 || `${at} needs x > 0 on a log axis.`,
          !st.yLog || pt.y > 0 || `${at} needs y > 0 on a log axis.`,
          ...group(`${at} group`, pt.group),
        ];
      }),
      ...(st.front ?? []).flatMap((l, i) => ref(`bubble front[${i}]`, l, labels)),
      ...(st.partitions ?? []).flatMap((p, i) =>
        ("from" in p ? [p.from, p.to] : [])
          .filter((e) => typeof e === "string")
          .flatMap((e) => ref(`bubble partitions[${i}] end`, e, labels)),
      ),
      ...(st.legendHidden ?? []).flatMap((n, i) => group(`bubble legendHidden[${i}]`, n)),
    ];
  },
  sankey: (st) => st.links.map((l) => l.source !== l.target || `Sankey link cannot self-loop on "${l.source}".`),
  table(st) {
    const n = st.columns.length;
    const headers = st.columns.map((c) => c.header);
    return [
      ...st.rows.map((r) => r.length <= n || `Table row "${String(r[0])}" has ${r.length} cells for ${n} columns.`),
      ...(st.groups ?? []).flatMap((g) => ends(`table group "${g.label}"`, g, headers)),
      ...st.rows.flatMap((r, ri) =>
        r.flatMap((v, ci) =>
          ci < n &&
          resolveKind(st as TableState, ri, ci) === "rating" &&
          v !== null &&
          String(v).trim() !== "" &&
          !ratingOf(v)
            ? [
                `table rating in row "${String(r[0])}", column "${st.columns[ci]!.header}" is ${show(v)}: ${useOneOf(v, RATINGS)}`,
              ]
            : [],
        ),
      ),
    ];
  },
  logoWall(st) {
    const names = st.groups.flatMap((g) => g.logos);
    const twice = [...new Set(names.filter((n, i) => names.indexOf(n) !== i))];
    return [
      ...twice.map((n) => `logoWall logo ${show(n)} appears more than once; a name appears once on the wall.`),
      ...(st.highlight ?? []).map(
        (n) => names.includes(n) || `logoWall highlight ${show(n)} is not a logo on the wall.${didYouMean(n, names)}`,
      ),
      st.perRow === undefined ||
        (Number.isInteger(st.perRow) && st.perRow >= 1) ||
        `logoWall perRow is ${show(st.perRow)}; use a whole number of at least 1.`,
    ];
  },
  agenda(st) {
    const titles = st.chapters.map((c) => c.title);
    return [
      ...ref("agenda current", st.current ?? undefined, titles),
      unique(titles) || "agenda chapter titles must be unique.",
    ];
  },
  processFlow(st) {
    const labels = st.steps.map((s) => s.label);
    return [
      unique(labels) || "processFlow step labels must be unique.",
      ...ref("processFlow current", st.current ?? undefined, labels),
      ...(st.groups ?? []).flatMap((g) => ends(`processFlow group "${g.label}"`, g, labels)),
      ...(st.cells ?? []).flatMap((c) => ends(`processFlow text box in "${c.row}"`, c, labels)),
      ...(st.rowGroups ?? []).flatMap((g) =>
        ends(
          `processFlow rowGroup "${g.label}"`,
          g,
          (st.rows ?? []).map((r) => r.title),
        ),
      ),
    ];
  },
  pie({ slices, holePct: hole, pulled }) {
    const labels = slices.map((s) => s.label);
    return [
      slices.some((s) => s.value > 0) || "pie needs at least one slice above 0.",
      !hole || (hole >= 10 && hole <= 90) || "pie holePct is 0 (pie) or 10 to 90 (doughnut).",
      ...ref("pie pulled slice", pulled, labels),
    ];
  },
  heatmap: (st) => [...matrixChecks(st), !st.domain || st.domain[0] < st.domain[1] || "Heatmap domain must increase."],
  bump: matrixChecks,
  smallMultiples: matrixChecks,
  boxPlot: () => [],
  treemap: (st) => [st.items.some((i) => i.value > 0) || "Treemap needs a positive value."],
  funnel: (st) => [st.items.some((i) => i.value > 0) || "Funnel needs a positive value."],
  symbol: () => [],
};

/** Specs that render but probably not as meant. */
const WARNINGS: { [K in SpecKind]?: (state: SpecState<K>) => Found } = {
  stackedColumn: (st) => [
    ...dupLabels("stackedColumn", st.columns),
    st.orientation !== "bar" || !st.series.some((s) => s.type === "table") ||
      "Horizontal bars do not display table series.",
  ],
  waterfall: (st) => dupLabels("waterfall", st.columns),
  mekko: (st) => [
    st.axis === "unit" ||
      st.columns.every((c) => c.width === undefined) ||
      'mekko columns set width, which only axis "unit" uses: on the percent axis a column is as wide as the total of its values.',
  ],
  gantt: ganttToday,
};

type Check = (state: ChartSpec["state"]) => Found;

/** Validates a chart spec and returns actionable errors before PPTX generation. */
export function validateChartSpec(spec: ChartSpec): ValidationResult {
  const kind = spec?.kind;
  const fail = (error: string): ValidationResult => ({ ok: false, errors: [error], warnings: [] });
  if (!SPEC_KINDS.includes(kind))
    return fail(`Unknown chart kind ${show(kind)}; ${useOneOf(kind, SPEC_KINDS)}`);
  if (!isObj(spec.state)) return fail(`${kind} needs a state object.`);
  const schema = schemaErrors(spec);
  const found: Found = [
    !("numberFormat" in spec.state) ||
      `${kind} numberFormat is gone: set locale (a BCP 47 tag such as "de-DE") for the decimal mark and grouping, and grouping: false to print thousands ungrouped.`,
    typeof spec.state.locale !== "string" ||
      isLocale(spec.state.locale) ||
      `${kind} locale ${show(spec.state.locale)} is not a BCP 47 language tag; use one such as "en-US", "en-GB" or "de-DE".`,
  ];
  let warnings: string[] = [];
  try {
    found.push(...(CHECKS[kind] as Check)(spec.state));
    warnings = failed((WARNINGS[kind] as Check | undefined)?.(spec.state) ?? []);
  } catch (e) {
    // The checks read a well-typed state; on a state the schema rejects they may fail, and its errors say why.
    if (schema.length === 0) throw e;
  }
  const errors = [...schema, ...failed(found)];
  return errors.length === 0 ? { ok: true, warnings } : { ok: false, errors, warnings };
}
