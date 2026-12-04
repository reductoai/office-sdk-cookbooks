import type { ChartCommon } from "./components/shared.ts";
import type { ThinkCellChartSpec } from "./spec.ts";
import type { BubblePoint } from "./components/bubble.ts";
import type { StackedColumnCategory } from "./components/column-state.ts";
import type { MekkoColumn } from "./components/mekko.ts";
import type { GanttRow } from "./components/gantt.ts";
import type { SeriesSpec } from "./components/lines.ts";

/** Errors stop the insert; warnings name a spec that renders but probably not as meant. */
export type ValidationResult =
  | { ok: true; warnings: string[] }
  | { ok: false; errors: string[]; warnings: string[] };

type ChartKindKey = ThinkCellChartSpec["kind"];
type SpecState<K extends ChartKindKey> = Omit<
  Extract<ThinkCellChartSpec, { kind: K }>["state"],
  keyof ChartCommon
>;
type KeySet<T> = Record<keyof Required<T>, true>;
type Issues = { errors: string[]; warnings: string[] };

const keys = <T>(set: KeySet<T>) => Object.keys(set);

/** Every field each kind's state takes; tsc fails when a state type gains one not listed here. */
const STATE_KEYS: { [K in ChartKindKey]: KeySet<SpecState<K>> } = {
  stackedColumn: {
    ...{ series: true, columns: true, widthPt: true, heightPt: true, fontSize: true, area: true },
    ...{ orientation: true, layout: true, normalized100: true, baseRow: true, segmentOrder: true },
    transposed: true,
    ...{ categoryOrder: true, segmentLabels: true, showTotals: true, showConnectors: true },
    ...{ legendPosition: true, legendLayout: true, gapWidth: true, unitPrefix: true },
    ...{ unitSuffix: true, decimals: true, errorBars: true, valueAxis: true, axisMin: true },
    ...{ axisMax: true, gridlines: true, axisTitle: true, axisSide: true, secondaryUnit: true },
    ...{ secondaryAxis: true, cagrArrows: true, diffArrows: true, valueLine: true },
    ...{ valueBreak: true, interpolate: true, logScale: true, categoryBreaks: true },
    datasheet: true,
  },
  waterfall: {
    ...{ series: true, columns: true, widthPt: true, heightPt: true, fontSize: true },
    ...{ unitPrefix: true, unitSuffix: true, decimals: true, valueBreak: true },
    ...{ categoryBreaks: true, datasheet: true, totalColor: true, arrows: true },
    ...{ stepTotals: true, categoryAxis: true, showLegend: true, baseRow: true },
    transposed: true,
  },
  mekko: {
    ...{ series: true, columns: true, widthPt: true, heightPt: true, fontSize: true },
    ...{ unitPrefix: true, unitSuffix: true, decimals: true, datasheet: true, bracket: true },
    ...{ percentAxis: true, axis: true, other: true, baseRow: true, widthRow: true },
    transposed: true,
  },
  gantt: {
    ...{ widthPt: true, heightPt: true, fontSize: true, datasheet: true, rows: true },
    ...{ rangeStart: true, rangeEnd: true, today: true, todayLabel: true, showOwner: true },
    ...{ showHarveyBalls: true, accentColor: true, summaryColor: true, milestoneColor: true },
    shading: true,
  },
  tornado: {
    ...{ widthPt: true, heightPt: true, unitPrefix: true, unitSuffix: true, decimals: true },
    ...{ datasheet: true, rows: true, mode: true, sortBySwing: true, baseLabel: true },
    ...{ base: true, leftSeries: true, rightSeries: true, transposed: true },
  },
  bubble: {
    ...{ kind: true, widthPt: true, heightPt: true, fontSize: true, gridlines: true },
    ...{ datasheet: true, points: true, xAxisTitle: true, yAxisTitle: true, xPrefix: true },
    ...{ xSuffix: true, yPrefix: true, ySuffix: true, sizePrefix: true, sizeSuffix: true },
    ...{ sizeTitle: true, sizeLegend: true, xSplit: true, ySplit: true, quadrants: true },
    ...{ partitions: true, xLog: true, yLog: true, trendline: true, groups: true },
  },
  sankey: {
    ...{ widthPt: true, heightPt: true, unitPrefix: true, unitSuffix: true, datasheet: true },
    ...{ links: true, nodeColors: true, colors: true },
  },
  table: {
    ...{ columns: true, widthPt: true, heightPt: true, fontSize: true, datasheet: true },
    ...{ rows: true, accentColor: true, barColor: true, cellKinds: true },
  },
  agenda: {
    ...{ widthPt: true, heightPt: true, fontSize: true, datasheet: true, chapters: true },
    ...{ current: true, part: true, agendaId: true, highlightColor: true, fillColor: true },
    style: true,
  },
  processFlow: {
    ...{ widthPt: true, heightPt: true, fontSize: true, datasheet: true, rows: true },
    ...{ groups: true, current: true, steps: true, numbered: true, showRowTitles: true },
    ...{ striping: true, stepColor: true, groupColor: true, cells: true },
  },
  pie: {
    ...{ widthPt: true, heightPt: true, fontSize: true, unitPrefix: true, unitSuffix: true },
    ...{ decimals: true, datasheet: true, colors: true, slices: true, holePct: true },
    ...{ order: true, rotation: true, labelContent: true, categories: true, title: true },
    ...{ pulled: true, transposed: true },
  },
  symbol: {
    ...{ kind: true, widthPt: true, heightPt: true, fill: true, mark: true, color: true },
    sizePt: true,
  },
};

const SERIES_KEYS = keys<SeriesSpec>({
  ...{ axis: true, color: true, name: true, type: true, netJoin: true, marker: true },
  ...{ smooth: true, lineStyle: true, labels: true, unit: true },
});
const COLUMN_KEYS = keys<StackedColumnCategory>({ label: true, values: true, hundred: true });
const MEKKO_COLUMN_KEYS = keys<MekkoColumn>({
  ...{ label: true, values: true, width: true, hundred: true },
});
const POINT_KEYS = keys<BubblePoint>({ label: true, x: true, y: true, size: true, group: true });
const ROW_KEYS = keys<GanttRow>({
  ...{ kind: true, color: true, workstream: true, task: true, start: true, end: true },
  ...{ barLabel: true, dates: true, progress: true, owner: true, anchor: true },
});

const MARKERS = ["none", "circle", "square", "diamond", "triangle"];
const SERIES_ENUMS: [keyof SeriesSpec, string[]][] = [
  ["type", ["column", "line", "net", "table"]],
  ["axis", ["primary", "secondary"]],
  ["netJoin", ["none", "connectors", "step"]],
  ["marker", MARKERS],
  ["lineStyle", ["solid", "dash", "none"]],
  ["labels", ["none", "all", "last"]],
];
const COLUMN_ENUMS: [string, string[]][] = [
  ["orientation", ["column", "bar"]],
  ["layout", ["stacked", "100%", "clustered"]],
  ["segmentOrder", ["sheet", "reverse"]],
  ["categoryOrder", ["sheet", "reverse", "descending", "ascending"]],
  ["segmentLabels", ["percent", "value", "both", "none"]],
  ["legendPosition", ["top", "bottom", "series", "none"]],
  ["legendLayout", ["row", "grid2"]],
  ["axisSide", ["start", "end"]],
];

const need = (ok: boolean, msg: string) => (ok ? [] : [msg]);
const list = (xs: readonly string[]) => xs.map((x) => JSON.stringify(x)).join(", ");
const isObj = (v: unknown): v is Record<string, unknown> =>
  typeof v === "object" && v !== null && !Array.isArray(v);

function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0]!;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const next = Math.min(row[j]! + 1, row[j - 1]! + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = row[j]!;
      row[j] = next;
    }
  }
  return row[b.length]!;
}

/** The closest allowed name, as a hint after an unknown one. */
function didYouMean(name: string, allowed: readonly string[]): string {
  const lower = name.toLowerCase();
  const best = allowed
    .map((a) => ({ a, d: a.toLowerCase() === lower ? 0 : distance(lower, a.toLowerCase()) }))
    .sort((x, y) => x.d - y.d)[0];
  return best && best.d <= Math.max(2, Math.floor(name.length / 3))
    ? ' Did you mean "' + best.a + '"?'
    : "";
}

function unknownKeys(where: string, obj: unknown, allowed: readonly string[]): string[] {
  if (!isObj(obj)) return [];
  return Object.keys(obj)
    .filter((k) => !allowed.includes(k))
    .map((k) => where + ' has no field "' + k + '".' + didYouMean(k, allowed));
}

function oneOf(where: string, value: unknown, allowed: readonly string[]): string[] {
  if (value === undefined || allowed.includes(value as string)) return [];
  return [
    where +
      " is " +
      JSON.stringify(value) +
      "; use one of " +
      list(allowed) +
      "." +
      didYouMean(String(value), allowed),
  ];
}

function enums(where: string, obj: Record<string, unknown>, table: [string, string[]][]): string[] {
  return table.flatMap(([k, allowed]) => oneOf(where + " " + k, obj[k], allowed));
}

const finite = (where: string, v: unknown) =>
  v === undefined || (typeof v === "number" && Number.isFinite(v))
    ? []
    : [where + " must be a finite number, not " + JSON.stringify(v) + "."];

/** A name that must match one of a list, such as an arrow's category. */
function ref(where: string, name: unknown, have: readonly string[]): string[] {
  if (name === undefined || have.includes(name as string)) return [];
  return [
    where +
      " " +
      JSON.stringify(name) +
      " is not one of " +
      list(have) +
      "." +
      didYouMean(String(name), have),
  ];
}

const breakOk = (brk: { from: number; to: number } | null | undefined) =>
  !brk || (brk.from >= 0 && brk.to > brk.from);

function seriesIssues(kind: string, series: SeriesSpec[] | undefined): string[] {
  const names = (series ?? []).map((s) => s.name);
  return [
    ...need(Boolean(series?.length), kind + " requires at least 1 series."),
    ...need(new Set(names).size === names.length, kind + " series names must be unique."),
    ...(series ?? []).flatMap((s, i) => {
      const where = kind + ' series "' + (s.name ?? i) + '"';
      return [
        ...need(
          typeof s.name === "string" && s.name.trim() !== "",
          kind + " series " + i + " requires a name.",
        ),
        ...unknownKeys(where, s, SERIES_KEYS),
        ...enums(where, s as Record<string, unknown>, SERIES_ENUMS),
      ];
    }),
  ];
}

/** Category rows: a label, finite values and one value per series. */
function columnIssues(
  kind: string,
  cols: (StackedColumnCategory | MekkoColumn)[] | undefined,
  nSeries: number,
  allowed = COLUMN_KEYS,
) {
  return (cols ?? []).flatMap((col, i) => {
    const where = kind + ' column "' + (col.label ?? i) + '"';
    const values = Array.isArray(col.values) ? col.values : [];
    return [
      ...need(
        typeof col.label === "string" && col.label.trim() !== "",
        "Every " + kind + " column requires a non-empty label.",
      ),
      ...unknownKeys(where, col, allowed),
      ...need(Array.isArray(col.values), where + " requires values."),
      ...need(
        !Array.isArray(col.values) || values.length === nSeries,
        where + " has " + values.length + " values for " + nSeries + " series.",
      ),
      ...values.flatMap((v, j) => (v === null ? [] : finite(where + " value " + (j + 1), v))),
      ...finite(where + " hundred", "hundred" in col ? col.hundred : undefined),
      ...finite(where + " width", "width" in col ? col.width : undefined),
    ];
  });
}

function dupLabels(kind: string, labels: string[]): string[] {
  const seen = new Set<string>();
  const dups = new Set(labels.filter((l) => seen.has(l) || !seen.add(l)));
  return [...dups].map(
    (l) => kind + ' category "' + l + '" appears twice; arrows find only the first.',
  );
}

const SPREAD_HINT =
  "A spread DEFAULT_* sample brings its own arrows: set cagrArrows and diffArrows to [] or to your categories.";

function columnArrows(st: SpecState<"stackedColumn">): string[] {
  const errs = arrowRefs(st);
  return errs.length && errs.some((e) => e.includes("Arrows[")) ? [...errs, SPREAD_HINT] : errs;
}

function arrowRefs(st: SpecState<"stackedColumn">): string[] {
  const labels = (st.columns ?? []).map((c) => c.label);
  const names = (st.series ?? []).map((s) => s.name);
  return [
    ...(st.cagrArrows ?? []).flatMap((a, i) => [
      ...ref("stackedColumn cagrArrows[" + i + "].from", a.from, labels),
      ...ref("stackedColumn cagrArrows[" + i + "].to", a.to, labels),
      ...ref("stackedColumn cagrArrows[" + i + "].series", a.series, names),
    ]),
    ...(st.diffArrows ?? []).flatMap((a, i) => [
      ...ref("stackedColumn diffArrows[" + i + "].from", a.from, labels),
      ...ref("stackedColumn diffArrows[" + i + "].to", a.to, labels),
      ...ref("stackedColumn diffArrows[" + i + "].series", a.series, names),
      ...oneOf("stackedColumn diffArrows[" + i + "].mode", a.mode, ["percent", "delta"]),
    ]),
    ...(st.errorBars ?? [])
      .filter((b) => ![b.from, b.to].every((n) => names.includes(n)))
      .map((b) => "stackedColumn errorBars " + b.from + "→" + b.to + " must name two series."),
    ...(st.categoryBreaks ?? []).flatMap((b) => ref("stackedColumn categoryBreaks", b, labels)),
  ];
}

function stackedColumn(st: SpecState<"stackedColumn">): Issues {
  return {
    errors: [
      ...seriesIssues("stackedColumn", st.series),
      ...need(Boolean(st.columns?.length), "stackedColumn requires at least 1 column."),
      ...columnIssues("stackedColumn", st.columns, st.series?.length ?? 0),
      ...enums("stackedColumn", st as Record<string, unknown>, COLUMN_ENUMS),
      ...need(breakOk(st.valueBreak), "stackedColumn valueBreak needs 0 <= from < to."),
      ...columnArrows(st),
      ...finite("stackedColumn valueLine.value", st.valueLine?.value),
      ...finite("stackedColumn axisMin", st.axisMin),
      ...finite("stackedColumn axisMax", st.axisMax),
    ],
    warnings: dupLabels(
      "stackedColumn",
      (st.columns ?? []).map((c) => c.label),
    ),
  };
}

function waterfall(st: SpecState<"waterfall">): Issues {
  const labels = (st.columns ?? []).map((c) => c.label);
  const n = st.series?.length ?? 0;
  return {
    errors: [
      ...seriesIssues("waterfall", st.series),
      ...need((st.columns?.length ?? 0) >= 2, "waterfall requires at least 2 columns."),
      ...need(breakOk(st.valueBreak), "waterfall valueBreak needs 0 <= from < to."),
      ...oneOf("waterfall categoryAxis", st.categoryAxis, ["bottom", "top"]),
      ...(st.columns ?? []).flatMap((c, i) => {
        const where = 'waterfall column "' + (c.label ?? i) + '"';
        if (c.kind !== "step") return oneOf(where + " kind", c.kind, ["step", "total"]);
        const values = Array.isArray(c.values) ? c.values : [];
        return [
          ...need(
            values.length === n,
            where + " has " + values.length + " values for " + n + " series.",
          ),
          ...values.flatMap((v, j) => finite(where + " value " + (j + 1), v)),
        ];
      }),
      ...(st.arrows ?? []).flatMap((a, i) => [
        ...ref("waterfall arrows[" + i + "].from", a.from, labels),
        ...ref("waterfall arrows[" + i + "].to", a.to, labels),
        ...oneOf("waterfall arrows[" + i + "].mode", a.mode, ["percent", "delta"]),
        ...oneOf("waterfall arrows[" + i + "].kind", a.kind, ["level", "total"]),
      ]),
    ],
    warnings: dupLabels("waterfall", labels),
  };
}

function mekko(st: SpecState<"mekko">): Issues {
  return {
    errors: [
      ...seriesIssues("mekko", st.series),
      ...need(Boolean(st.columns?.length), "mekko requires at least 1 column."),
      ...columnIssues("mekko", st.columns, st.series?.length ?? 0, MEKKO_COLUMN_KEYS),
      ...(st.columns ?? [])
        .filter((c) => (c.values ?? []).some((v) => typeof v === "number" && v < 0))
        .map(
          (c) => 'mekko column "' + c.label + '" has a negative value; a mekko only stacks shares.',
        ),
      ...oneOf("mekko axis", st.axis, ["percent", "unit"]),
    ],
    warnings: [],
  };
}

const dateOk = (d: unknown) => typeof d === "string" && !Number.isNaN(Date.parse(d));

function ganttRow(r: GanttRow, i: number): string[] {
  const where = 'gantt row "' + (r.task ?? i) + '"';
  return [
    ...need(Boolean(r.task?.trim()), "Every gantt row requires a non-empty task."),
    ...unknownKeys(where, r, ROW_KEYS),
    ...oneOf(where + " kind", r.kind, ["bar", "milestone", "summary", "arrow", "bracket"]),
    ...need(dateOk(r.start), 'Invalid start date "' + r.start + '" on task "' + r.task + '".'),
    ...need(
      r.end === undefined || dateOk(r.end),
      'Invalid end date "' + r.end + '" on task "' + r.task + '".',
    ),
    ...need(
      !dateOk(r.start) || !dateOk(r.end) || Date.parse(r.end!) >= Date.parse(r.start),
      where + " ends before it starts.",
    ),
    ...need(
      r.progress === undefined || (r.progress >= 0 && r.progress <= 1),
      where + " progress is a share from 0 to 1.",
    ),
  ];
}

function gantt(st: SpecState<"gantt">): Issues {
  const range = [st.rangeStart, st.rangeEnd];
  const inRange =
    !st.today ||
    !range.every(dateOk) ||
    !dateOk(st.today) ||
    (Date.parse(st.today) >= Date.parse(st.rangeStart!) &&
      Date.parse(st.today) <= Date.parse(st.rangeEnd!));
  return {
    errors: [
      ...need(Boolean(st.rows?.length), "gantt requires at least 1 row."),
      ...(st.rows ?? []).flatMap(ganttRow),
      ...range.flatMap((d, i) =>
        need(
          d === undefined || dateOk(d),
          "gantt " + (i ? "rangeEnd" : "rangeStart") + ' "' + d + '" is not a date.',
        ),
      ),
      ...need(
        !range.every(dateOk) || Date.parse(st.rangeEnd!) > Date.parse(st.rangeStart!),
        "gantt rangeEnd must be after rangeStart.",
      ),
      ...need(!st.today || dateOk(st.today), 'gantt today "' + st.today + '" is not a date.'),
    ],
    warnings: need(
      inRange,
      'gantt today "' + st.today + '" is outside the range, so no today line is drawn.',
    ),
  };
}

function bubble(st: SpecState<"bubble">): Issues {
  const groups = st.groups?.map((g) => g.name);
  const isBubble = st.kind !== "scatter";
  return {
    errors: [
      ...need(Boolean(st.points?.length), "bubble requires at least 1 point."),
      ...oneOf("bubble kind", st.kind, ["bubble", "scatter"]),
      ...oneOf("bubble gridlines", st.gridlines, ["horizontal", "vertical", "both"]),
      ...(st.points ?? []).flatMap((pt, i) => {
        const where = 'bubble point "' + (pt.label ?? i) + '"';
        return [
          ...unknownKeys(where, pt, POINT_KEYS),
          ...finite(where + " x", pt.x),
          ...finite(where + " y", pt.y),
          ...need(!isBubble || pt.size > 0, 'Bubble "' + pt.label + '" must have size > 0.'),
          ...need(!st.xLog || pt.x > 0, where + " needs x > 0 on a log axis."),
          ...need(!st.yLog || pt.y > 0, where + " needs y > 0 on a log axis."),
          ...(groups ? ref(where + " group", pt.group, groups) : []),
        ];
      }),
      ...(st.groups ?? []).flatMap((g) =>
        oneOf('bubble group "' + g.name + '" marker', g.marker, MARKERS.slice(1)),
      ),
    ],
    warnings: [],
  };
}

function processFlow(st: SpecState<"processFlow">): Issues {
  const labels = (st.steps ?? []).map((s) => s.label);
  return {
    errors: [
      ...need(Boolean(st.steps?.length), "processFlow requires at least 1 step."),
      ...need(new Set(labels).size === labels.length, "processFlow step labels must be unique."),
      ...ref("processFlow current", st.current ?? undefined, labels),
      ...oneOf("processFlow striping", st.striping, ["none", "rows", "columns"]),
      ...(st.groups ?? []).flatMap((g) => [
        ...ref('processFlow group "' + g.label + '" from', g.from, labels),
        ...ref('processFlow group "' + g.label + '" to', g.to, labels),
      ]),
      ...(st.cells ?? []).flatMap((c) => [
        ...ref('processFlow text box in "' + c.row + '" from', c.from, labels),
        ...ref('processFlow text box in "' + c.row + '" to', c.to, labels),
        ...oneOf('processFlow text box in "' + c.row + '" fill', c.fill, [
          "none",
          "accent",
          "tint",
          "grey",
        ]),
      ]),
    ],
    warnings: [],
  };
}

function pie(st: SpecState<"pie">): Issues {
  return {
    errors: [
      ...need(Boolean(st.slices?.length), "pie requires at least 1 slice."),
      ...(st.slices ?? [])
        .filter((s) => !Number.isFinite(s.value) || s.value < 0)
        .map((s) => 'pie slice "' + s.label + '" needs a value of 0 or more.'),
      ...need(
        (st.slices ?? []).some((s) => s.value > 0),
        "pie needs at least one slice above 0.",
      ),
      ...need(
        st.holePct === undefined || st.holePct === 0 || (st.holePct >= 10 && st.holePct <= 90),
        "pie holePct is 0 (pie) or 10 to 90 (doughnut).",
      ),
      ...ref(
        "pie pulled slice",
        st.pulled,
        (st.slices ?? []).map((s) => s.label),
      ),
      ...oneOf("pie order", st.order, ["sheet-cw", "sheet-ccw", "asc-cw", "desc-cw"]),
      ...oneOf("pie labelContent", st.labelContent, ["percent", "value", "both"]),
      ...oneOf("pie categories", st.categories, ["outside", "legend", "none"]),
    ],
    warnings: [],
  };
}

const errorsOnly =
  <K extends ChartKindKey>(fn: (st: SpecState<K>) => string[]) =>
  (st: SpecState<K>): Issues => ({ errors: fn(st), warnings: [] });

const TABLE_KINDS = ["text", "number", "harvey", "check", "bar"];

const VALIDATORS: { [K in ChartKindKey]: (state: SpecState<K>) => Issues } = {
  stackedColumn,
  waterfall,
  mekko,
  gantt,
  tornado: errorsOnly<"tornado">((st) => [
    ...need(Boolean(st.rows?.length), "tornado requires at least 1 row."),
    ...oneOf("tornado mode", st.mode, ["tornado", "butterfly"]),
    ...(st.rows ?? []).flatMap((r) => [
      ...finite('tornado row "' + r.label + '" left', r.left),
      ...finite('tornado row "' + r.label + '" right', r.right),
    ]),
  ]),
  bubble,
  sankey: errorsOnly<"sankey">((st) => [
    ...need(Boolean(st.links?.length), "sankey requires at least 1 link."),
    ...(st.links ?? []).flatMap((l) => [
      ...need(l.value > 0, "Sankey link " + l.source + " -> " + l.target + " must have value > 0."),
      ...need(l.source !== l.target, 'Sankey link cannot self-loop on "' + l.source + '".'),
    ]),
  ]),
  table: errorsOnly<"table">((st) => [
    ...need(Boolean(st.columns?.length), "table requires at least 1 column."),
    ...need(Boolean(st.rows?.length), "table requires at least 1 row."),
    ...(st.columns ?? []).flatMap((c) =>
      oneOf('Table column "' + c.header + '" kind', c.kind, [...TABLE_KINDS, "auto"]),
    ),
    ...Object.entries(st.cellKinds ?? {}).flatMap(([key, k]) =>
      oneOf('Table cell "' + key.replace("\u0001", " / ") + '" kind', k, TABLE_KINDS),
    ),
    ...(st.rows ?? [])
      .filter((r) => Array.isArray(r) && r.length > (st.columns?.length ?? 0))
      .map(
        (r) =>
          'Table row "' +
          String(r[0]) +
          '" has ' +
          r.length +
          " cells for " +
          st.columns?.length +
          " columns.",
      ),
  ]),
  agenda: errorsOnly<"agenda">((st) => [
    ...need(Boolean(st.chapters?.length), "agenda requires at least 1 chapter."),
    ...ref(
      "agenda current",
      st.current ?? undefined,
      (st.chapters ?? []).map((c) => c.title),
    ),
    ...need(
      new Set((st.chapters ?? []).map((c) => c.title)).size === (st.chapters ?? []).length,
      "agenda chapter titles must be unique.",
    ),
    ...oneOf("agenda style", st.style, ["boxed", "flat", "plain"]),
  ]),
  processFlow,
  pie,
  symbol: errorsOnly<"symbol">((st) => [
    ...oneOf("symbol kind", st.kind, ["harvey", "check"]),
    ...need(
      st.fill === undefined || (st.fill >= 0 && st.fill <= 1),
      "symbol fill is a share from 0 to 1.",
    ),
    ...oneOf("symbol mark", st.mark, ["check", "cross", "empty"]),
  ]),
};

const KINDS = Object.keys(VALIDATORS);

const COMMON_KEYS: KeySet<ChartCommon> = { numberFormat: true };

function commonErrors(kind: string, state: ChartCommon): string[] {
  const f = state.numberFormat;
  if (f === undefined) return [];
  if (!isObj(f)) return [kind + " numberFormat is an object { decimal, group }."];
  return [
    ...unknownKeys(kind + " numberFormat", f, ["decimal", "group"]),
    ...oneOf(kind + " numberFormat decimal", f.decimal, [".", ","]),
    ...oneOf(kind + " numberFormat group", f.group, ["", ",", ".", " ", "\u202f"]),
    ...need(
      (f.decimal ?? ".") !== f.group,
      kind + " numberFormat's decimal mark and group separator must differ.",
    ),
  ];
}

/** Validates a chart spec and returns actionable errors before PPTX generation. */
export function validateChartSpec(spec: ThinkCellChartSpec): ValidationResult {
  if (!KINDS.includes(spec?.kind))
    return {
      ok: false,
      errors: [
        "Unknown chart kind " +
          JSON.stringify(spec?.kind) +
          "; use one of " +
          list(KINDS) +
          "." +
          didYouMean(String(spec?.kind), KINDS),
      ],
      warnings: [],
    };
  if (!isObj(spec.state))
    return { ok: false, errors: [spec.kind + " needs a state object."], warnings: [] };
  const validate = VALIDATORS[spec.kind] as (state: ThinkCellChartSpec["state"]) => Issues;
  const { errors, warnings } = validate(spec.state);
  const allowed = [...Object.keys(STATE_KEYS[spec.kind]), ...keys<ChartCommon>(COMMON_KEYS)];
  const unknown = unknownKeys(spec.kind, spec.state, allowed);
  const all = [...unknown, ...commonErrors(spec.kind, spec.state), ...errors];
  return all.length === 0 ? { ok: true, warnings } : { ok: false, errors: all, warnings };
}
