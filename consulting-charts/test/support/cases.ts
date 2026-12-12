import * as charts from "../../src/core/analytics.ts";
import * as samples from "../../src/core/analytics-samples.ts";
// Perturbed variants of every demo component: data scale, label lengths, options, frame size and font size.
import * as C from "../../src/core/components/index.ts";
import { agendaScene } from "../../src/core/components/agenda.ts";
import { bubbleScene } from "../../src/core/components/bubble.ts";
import type { Scene } from "../../src/core/chart/scene.ts";
import { ganttScene } from "../../src/core/components/gantt.ts";
import { pieScene } from "../../src/core/components/pie.ts";
import { mekkoScene } from "../../src/core/components/mekko.ts";
import { DEFAULT_TABLE, DEFAULT_TICK_MATRIX, DEFAULT_TRENDS_TABLE, RATINGS, tableScene } from "../../src/core/components/table.ts";
import { DEFAULT_LOGO_WALL, logoWallScene } from "../../src/core/components/logo-wall.ts";
import { DEFAULT_VALUE_CHAIN, processFlowScene } from "../../src/core/components/process-flow.ts";
import { DEFAULT_SANKEY, sankeyScene } from "../../src/core/components/sankey.ts";
import { familyScene } from "../../src/core/components/column/index.ts";
import { tornadoScene } from "../../src/core/components/tornado.ts";
import { waterfallScene } from "../../src/core/components/waterfall.ts";

// Deterministic PRNG
let seed = 1;
/** Restarts the generator, so variant i of a case is the same on every run. */
export const reseed = (s: number) => void (seed = s);
const rnd = () => (seed = (seed * 1103515245 + 12345) % 2 ** 31) / 2 ** 31;
const pick = <T>(xs: readonly T[]) => xs[Math.floor(rnd() * xs.length)]!;
const scaleNum = (v: number) => {
  const m = pick([0.1, 0.5, 1, 1, 2, 10, 100]);
  return Math.round(v * m * (0.5 + rnd()) * 100) / 100;
};
const longName = (s: string) =>
  pick([s, s, s + " " + s, "X", s.toUpperCase() + " and partners worldwide"]);
const size = (s: { widthPt: number; heightPt: number }) => ({
  widthPt: Math.round(s.widthPt * pick([0.4, 0.6, 1, 1, 1.4])),
  heightPt: Math.round(s.heightPt * pick([0.5, 0.75, 1, 1, 1.4])),
});

export type Case = {
  name: string;
  base: any;
  mutate: (s: any) => any;
  /** A chart on the kernel: its pure scene builder, checked by test/scene-invariants.test.ts. */
  scene?: (s: any) => Scene;
};
/** Renames the series, keeping the error bars that name them attached. */
function renamed(s: any, out: any) {
  const names = new Map<string, string>(s.series.map((x: any) => [x.name, longName(x.name)]));
  // An axis minimum stays under the scaled data, as a user would keep it.
  const lowest = Math.min(
    ...out.columns.flatMap((c: any) => c.values.filter((v: unknown) => typeof v === "number")),
  );
  const axisMin =
    out.axisMin === undefined ? undefined : Math.min(out.axisMin, Math.floor(lowest * 0.8));
  return {
    ...out,
    axisMin,
    series: s.series.map((x: any) => ({ ...x, name: names.get(x.name) })),
    errorBars: s.errorBars?.map((b: any) => ({
      ...b,
      from: names.get(b.from) ?? b.from,
      to: names.get(b.to) ?? b.to,
    })),
  };
}

const sc = (base: any, name: string): Case => ({
  name,
  base,
  scene: familyScene,
  mutate: (s) =>
    renamed(s, {
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 10, 14, 18]),
      segmentLabels: pick([s.segmentLabels, "value", "percent", "both", "none"]),
      showTotals: pick([s.showTotals, true, false]),
      legendPosition: pick([s.legendPosition, "top", "bottom", "series", "none"]),
      gapWidth: pick([s.gapWidth, 0, 20, 150]),
      decimals: pick([s.decimals, 0, 2]),
      interpolate: pick([false, true]),
      axisMax: rnd() < 0.15 ? pick([1, 500, 5000]) : undefined,
      gridlines: rnd() < 0.3,
      axisSide: rnd() < 0.3 ? "end" : undefined,
      axisTitle:
        rnd() < 0.3 ? pick(["€bn", "Revenue in € millions", longName("Units")]) : undefined,
      columns: s.columns.map((c: any) => ({
        ...c,
        label: rnd() < 0.15 ? longName(c.label) : c.label,
        values: c.values.map((v: number | null, si: number) =>
          v === null || (s.series[si]?.type === "line" && rnd() < 0.08)
            ? null
            : rnd() < 0.1
              ? 0
              : scaleNum(v),
        ),
      })),
    }),
});

/** A column chart with a net line at 90% of each stack's total. */
const withNet = (base: any, netJoin: string) => ({
  ...base,
  series: [...base.series, { name: "Target", color: "#C00000", type: "net", netJoin }],
  columns: base.columns.map((c: any) => {
    const t = c.values.reduce((a: number, v: number | null) => a + (v ?? 0), 0);
    return { ...c, values: [...c.values, Math.round(t * 90) / 100] };
  }),
});

/** A column chart with a growth row in its data table. */
const withTable = (base: any) => ({
  ...base,
  series: [
    ...base.series,
    { name: "Growth", color: "#000000", type: "table", unit: { suffix: "%", decimals: 1 } },
  ],
  columns: base.columns.map((c: any, i: number) => ({
    ...c,
    values: [...c.values, i === 0 ? null : Math.round(((i * 37) % 23) * 10 - 40) / 10],
  })),
});

/** A chart whose CAGR arrow also labels each series' own CAGR. */
const withSeriesCagr = (base: any) => ({
  ...base,
  cagrArrows: [
    {
      from: base.columns[0].label,
      to: base.columns[base.columns.length - 1].label,
      seriesLabels: true,
    },
  ],
});

/** A waterfall that crosses zero: negative totals, steps on both sides of the baseline. */
const SIGNED_WATERFALL = {
  ...C.DEFAULT_WATERFALL,
  columns: [
    { label: "Start", kind: "step", values: [10, 5] },
    { label: "Loss", kind: "step", values: [-25, -10] },
    { label: "Low", kind: "total" },
    { label: "Fees", kind: "step", values: [-6, -2] },
    { label: "Trough", kind: "total" },
    { label: "Gain", kind: "step", values: [30, 12] },
    { label: "End", kind: "total" },
  ],
  arrows: [
    { from: "Low", to: "Trough", mode: "delta" },
    { from: "Start", to: "End", mode: "percent" },
  ],
};

/** Stacks above, below and across zero. */
const SIGNED = {
  ...C.DEFAULT_STACKED_COLUMN,
  segmentLabels: "value",
  series: C.DEFAULT_STACKED_COLUMN.series.slice(0, 2),
  columns: [[-3, -2], [-5, -1], [4, 1], [5, -3], [-6, -3]].map((values, i) => ({ label: String(2020 + i), values })),
  cagrArrows: [],
  diffArrows: [],
};

/** Random difference and CAGR arrows between any two columns, as columns, bars or clusters. */
const arrowsCase = (c: Case): Case => ({
  ...c,
  mutate: (s) => {
    const out = c.mutate(s);
    const label = () => pick(out.columns).label;
    const negate = (v: number | null) => (v !== null && rnd() < 0.3 ? -v : v);
    return {
      ...out,
      orientation: rnd() < 0.3 ? "bar" : undefined,
      layout: rnd() < 0.3 ? "clustered" : undefined,
      columns: out.columns.map((col: any) => ({ ...col, values: col.values.map(negate) })),
      diffArrows: Array.from({ length: 1 + Math.floor(rnd() * 2) }, () => ({ from: label(), to: label(), mode: pick(["percent", "delta"]) })),
      cagrArrows: rnd() < 0.3 ? [{ from: label(), to: label() }] : [],
    };
  },
});

/** Fund cash flows: distributions up, capital calls stacked below 0, the net as a line. */
const FLOWS = {
  ...C.DEFAULT_STACKED_COLUMN,
  segmentLabels: "value",
  showTotals: false,
  legendPosition: "top",
  series: [
    { name: "Distributions", color: "#A61C1C" },
    { name: "Capital calls", color: "#9CA3AF" },
    { name: "Net cash flow", color: "#1F2937", type: "net", netJoin: "connectors" },
  ],
  columns: [-25, -30, -20, -15, -10, -5, -3, 0].map((call, i) => {
    const dist = [0, 2, 5, 10, 18, 25, 30, 35][i]!;
    return { label: "Y" + (i + 1), values: [dist, call, dist + call] };
  }),
  cagrArrows: [],
  diffArrows: [],
};

/** Quarterly revenue columns with the gross margin as a labelled line on the secondary axis, running across the columns. */
export const COMBO_QUARTERS: C.StackedColumnState = {
  widthPt: 864,
  heightPt: 380,
  layout: "stacked",
  segmentLabels: "value",
  unitPrefix: "$",
  decimals: 0,
  secondaryUnit: { suffix: "%", decimals: 1 },
  series: [
    { name: "Revenue, $m", color: "#1F3A5F" },
    { name: "Gross margin, %", color: "#C0504D", type: "line", axis: "secondary", marker: "circle", labels: "all" },
  ],
  columns: ["Q1-24", "Q2-24", "Q3-24", "Q4-24", "Q1-25", "Q2-25", "Q3-25", "Q4-25"].map((label, i) => ({
    label,
    values: [[82, 88, 91, 97, 104, 109, 118, 126][i]!, [61, 62, 62.5, 64, 65, 66.5, 67, 68][i]!],
  })),
  cagrArrows: [],
  diffArrows: [],
  valueLine: null,
};


/** Long text in every cell of a pattern, for its dense variant. */
const longer = (v: any) =>
  typeof v === "string" && v.length > 3 && !RATINGS.includes(v as never)
    ? v.split("\n").map((l) => `${l}, and **more so** in the regions with the most pressure on margins`).join("\n")
    : v;
/** Each pattern's sample with long text in a narrow frame. */
export const DENSE_TRENDS = {
  ...DEFAULT_TRENDS_TABLE,
  widthPt: 560,
  rows: DEFAULT_TRENDS_TABLE.rows.map((r) => r.map(longer)),
};
export const DENSE_TICKS = {
  ...DEFAULT_TICK_MATRIX,
  widthPt: 480,
  rows: DEFAULT_TICK_MATRIX.rows.map((r) => r.map((v, i) => (i === 0 ? `${v} Logistics Holdings` : v))),
};
export const DENSE_CHAIN = {
  ...DEFAULT_VALUE_CHAIN,
  widthPt: 560,
  rows: DEFAULT_VALUE_CHAIN.rows.map((r) => ({ ...r, cells: r.cells.map((c) => (c ? longer(c) : c)) })),
  cells: DEFAULT_VALUE_CHAIN.cells?.map((c) => ({ ...c, text: longer(c.text) })),
};

/** 40 logos with long names in a narrow frame. */
const LOGO_WORDS = ["Northbridge", "Consolidated", "Analytics", "Holdings", "Interactive", "Partners", "Industries", "Solutions", "Networks", "International"];
export const DENSE_LOGO_WALL = {
  ...DEFAULT_LOGO_WALL,
  widthPt: 420,
  heightPt: 300,
  highlight: ["Cinder Consolidated Holdings 1"],
  groups: ["Enterprise software vendors", "Systems integrators", "Data platforms", "Start-ups"].map((label, g) => ({
    label,
    logos: Array.from({ length: 10 }, (_, i) => `${["Ardent", "Bellwether", "Cinder", "Dovetail"][g]} ${LOGO_WORDS[i]} ${LOGO_WORDS[(i + g + 1) % 10]} ${i}`),
  })),
};
/** A logo wall varied in size, font size, names, per-row count and group sizes. */
const logoWallCase = (name: string, base: any): Case => ({
  name,
  base,
  scene: logoWallScene,
  mutate: (s) => ({
    ...s,
    ...size(s),
    fontSize: pick([undefined, 8, 14, 24]),
    perRow: pick([undefined, undefined, 1, 3, 6]),
    groups: s.groups.map((g: any, gi: number) => ({
      label: rnd() < 0.2 ? longName(g.label) : g.label,
      logos: g.logos.slice(0, Math.max(1, Math.ceil(g.logos.length * (0.3 + rnd())))).map((n: string, i: number) => (rnd() < 0.2 ? `${longName(n)} ${gi}.${i}` : n)),
    })),
  }),
});

/** A table pattern varied in size and text, keeping the headers its groups name. */
const tablePattern = (name: string, base: any): Case => ({
  name,
  base,
  scene: tableScene,
  mutate: (s) => ({
    ...s,
    ...size(s),
    fontSize: pick([undefined, 8, 14, "fit"]),
    rules: pick(["solid", "dashed", "none"]),
    rows: s.rows.map((r: any[]) => r.map((v, i) => (i === 0 ? longName(String(v)) : rnd() < 0.3 ? longer(v) : v))),
  }),
});
/** A value chain varied in size and text; row groups follow their renamed rows. */
const chainPattern = (name: string, base: any): Case => ({
  name,
  base,
  scene: processFlowScene,
  mutate: (s) => {
    const titles = new Map<string, string>(s.rows.map((r: any) => [r.title, rnd() < 0.2 ? longName(r.title) : r.title]));
    return {
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 12, 14]),
      rows: s.rows.map((r: any) => ({ ...r, title: titles.get(r.title), cells: r.cells.map((c: string) => (rnd() < 0.3 ? longer(c) : c)) })),
      rowGroups: s.rowGroups.map((g: any) => ({ ...g, from: titles.get(g.from), to: titles.get(g.to) })),
    };
  },
});

const analytical = (name: string, base: Case["base"], scene: Case["scene"]): Case => ({
  name,
  base,
  scene,
  mutate: (s) => ({
    ...s,
    widthPt: pick([480, 620, 720]),
    heightPt: pick([300, 350, 420]),
    fontSize: pick([10, 12, 14]),
    ...(s.items
      ? { items: s.items.map((v: any) => ({ ...v, value: Math.round(v.value * (0.7 + rnd())) })) }
      : { rows: s.rows.map((r: any) => ({ ...r, values: r.values.map((v: number) => v + Math.round(rnd() * 10)) })) }),
  }),
});
export const cases: Case[] = [
  {
    name: "horizontal-waterfall",
    base: { ...C.DEFAULT_WATERFALL, orientation: "bar" },
    scene: waterfallScene,
    mutate: s => ({
      ...s, reverseRows: pick([true, false]), fontSize: pick([10, 12, 14]),
      widthPt: pick([600, 720, 864]), heightPt: pick([350, 400, 460]),
    }),
  },
  analytical("heatmap", samples.DEFAULT_HEATMAP, charts.heatmapScene),
  analytical("bump", samples.DEFAULT_BUMP, charts.bumpScene),
  analytical("smallMultiples", samples.DEFAULT_SMALL_MULTIPLES, charts.smallMultiplesScene),
  analytical("boxPlot", samples.DEFAULT_BOX_PLOT, charts.boxPlotScene),
  analytical("funnel", samples.DEFAULT_FUNNEL, charts.funnelScene),
  analytical("treemap", samples.DEFAULT_TREEMAP, charts.treemapScene),

  logoWallCase("logo-wall", DEFAULT_LOGO_WALL),
  logoWallCase("logo-wall-rows", { ...DEFAULT_LOGO_WALL, layout: "rows" }),
  logoWallCase("logo-wall-plain", { ...DEFAULT_LOGO_WALL, groups: [{ label: "", logos: DEFAULT_LOGO_WALL.groups.flatMap((g) => g.logos) }] }),
  logoWallCase("logo-wall-dense", DENSE_LOGO_WALL),
  logoWallCase("logo-wall-dense-rows", { ...DENSE_LOGO_WALL, layout: "rows" }),
  tablePattern("trends-table", DEFAULT_TRENDS_TABLE),
  tablePattern("trends-table-dense", DENSE_TRENDS),
  tablePattern("tick-matrix", DEFAULT_TICK_MATRIX),
  tablePattern("tick-matrix-dense", DENSE_TICKS),
  chainPattern("value-chain", DEFAULT_VALUE_CHAIN),
  chainPattern("value-chain-dense", DENSE_CHAIN),
  sc(FLOWS, "negative"),
  sc(withSeriesCagr(C.DEFAULT_STACKED_COLUMN), "series-cagr"),
  sc(withSeriesCagr(C.DEFAULT_AREA_CHART), "area-cagr"),
  sc(C.DEFAULT_STACKED_COLUMN, "stacked"),
  sc(C.DEFAULT_CLUSTERED_COLUMN, "clustered"),
  sc(C.DEFAULT_STACKED_BAR, "bar"),
  sc(C.DEFAULT_LINE_CHART, "line"),
  sc(C.DEFAULT_COMBO_CHART, "combo"),
  sc(COMBO_QUARTERS, "combo-across"),
  sc(C.DEFAULT_AREA_CHART, "area"),
  sc(C.DEFAULT_AREA_100_CHART, "area100"),
  sc({ ...C.DEFAULT_STACKED_COLUMN, layout: "100%" }, "100%"),
  sc(C.DEFAULT_FOOTBALL_FIELD, "football"),
  sc(withNet(C.DEFAULT_STACKED_COLUMN, "step"), "net"),
  sc(withTable(C.DEFAULT_STACKED_COLUMN), "table-row"),
  arrowsCase(sc(SIGNED, "signed-arrows")),
  // The starter deck's half-width charts.
  sc(
    {
      ...C.DEFAULT_AREA_CHART,
      layout: "100%",
      segmentLabels: "percent",
      valueAxis: false,
      widthPt: 430,
      heightPt: 380,
    },
    "deck-area100",
  ),
  sc({ ...C.DEFAULT_CLUSTERED_COLUMN, widthPt: 430, heightPt: 380 }, "deck-clustered"),
  {
    name: "waterfall",
    base: C.DEFAULT_WATERFALL,
    scene: waterfallScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      series: s.series.map((x: any) => ({ ...x, name: longName(x.name) })),
      categoryAxis: rnd() < 0.3 ? "top" : undefined,
      columns: s.columns.map((c: any) =>
        c.kind === "step"
          ? {
              ...c,
              label: rnd() < 0.15 ? longName(c.label) : c.label,
              values: c.values.map((v: number) =>
                rnd() < 0.2 ? -scaleNum(Math.abs(v)) : scaleNum(v),
              ),
            }
          : c,
      ),
    }),
  },
  {
    name: "waterfall-arrows",
    base: SIGNED_WATERFALL,
    scene: waterfallScene,
    mutate: (s) => {
      const columns = s.columns.map((c: any) =>
        c.kind === "step" ? { ...c, values: c.values.map((v: number) => (rnd() < 0.3 ? -v : v) * pick([0.5, 1, 2])) } : c,
      );
      const label = () => pick(columns).label;
      const end = () => pick([undefined, undefined, "top", "bottom"]);
      return {
        ...s,
        ...size(s),
        fontSize: pick([undefined, 8, 14, 18]),
        stepTotals: rnd() < 0.3,
        columns,
        arrows: Array.from({ length: 1 + Math.floor(rnd() * 3) }, () => ({
          from: label(), to: label(), mode: pick(["percent", "delta"]), kind: rnd() < 0.2 ? "total" : "level", fromEnd: end(), toEnd: end(),
        })),
        cagrArrows: rnd() < 0.2 ? [{ from: label(), to: label() }] : [],
      };
    },
  },
  {
    name: "mekko",
    base: C.DEFAULT_MEKKO,
    scene: mekkoScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      axis: pick(["percent", "unit"]),
      other: rnd() < 0.4 ? { cutoff: pick([5, 15, 30]) } : null,
      series: s.series.map((x: any) => ({ ...x, name: longName(x.name) })),
      columns: s.columns.map((c: any) => ({
        ...c,
        label: rnd() < 0.15 ? longName(c.label) : c.label,
        values: c.values.map((v: number) => (rnd() < 0.1 ? 0 : scaleNum(v))),
      })),
    }),
  },
  {
    name: "pie",
    base: C.DEFAULT_PIE,
    scene: pieScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      holePct: pick([0, 50, 70]),
      rotation: Math.floor(rnd() * 360),
      labelContent: pick(["percent", "value", "both"]),
      categories: pick(["outside", "legend", "none"]),
      pulled: rnd() < 0.3 ? s.slices[0].label : undefined,
      slices: s.slices.map((x: any) => ({
        ...x,
        label: longName(x.label),
        value: rnd() < 0.2 ? scaleNum(x.value) / 20 : scaleNum(x.value),
      })),
    }),
  },
  {
    name: "bubble",
    base: C.DEFAULT_BUBBLE_MATRIX,
    scene: bubbleScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      trendline: pick([true, false]),
      gridlines: pick([undefined, "horizontal", "both"]),
      kind: pick(["bubble", "scatter"]),
      xLog: rnd() < 0.3,
      yLog: rnd() < 0.2,
      points: s.points.map((p: any) => ({
        ...p,
        label: longName(p.label),
        x: p.x * (rnd() < 0.3 ? 10 ** (rnd() * 3 - 1) : 0.8 + rnd() * 0.4),
        y: p.y * (0.8 + rnd() * 0.4),
        size: scaleNum(p.size),
      })),
    }),
  },
  {
    name: "scatter",
    base: C.DEFAULT_SCATTER,
    scene: bubbleScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      trendline: pick([true, false]),
      partitions:
        rnd() < 0.5
          ? [
              { y: [pick(s.points).y, pick(s.points).y] },
              ...(rnd() < 0.3 ? [{ x: [pick(s.points).x, pick(s.points).x] }] : []),
            ]
          : undefined,
      points: s.points.map((p: any) => ({
        ...p,
        label: longName(p.label),
        x: p.x * (0.8 + rnd() * 0.4),
        y: p.y * (0.8 + rnd() * 0.4),
        size: scaleNum(p.size),
      })),
    }),
  },
  {
    name: "tornado",
    base: C.DEFAULT_TORNADO,
    scene: tornadoScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      mode: pick(["tornado", "butterfly"]),
      rows: s.rows.map((r: any) => ({
        ...r,
        label: longName(r.label),
        left: scaleNum(r.left),
        right: scaleNum(r.right),
      })),
    }),
  },
  {
    name: "gantt",
    base: C.DEFAULT_GANTT,
    scene: ganttScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      rangeEnd: pick([s.rangeEnd, s.rangeEnd, "2026-03-31", "2026-02-15", "2027-12-31"]),
      shading: pick([s.shading, [], [{ start: "2025-12-01", end: "2026-01-20" }]]),
      rows: s.rows.map((r: any) => ({
        ...r,
        task: longName(r.task),
        owner: r.owner && longName(r.owner),
        barLabel: r.barLabel && longName(r.barLabel),
        kind: r.kind === "bar" ? pick(["bar", "bar", "arrow", "bracket"]) : r.kind,
        dates: pick([undefined, true, false]),
      })),
    }),
  },
  {
    name: "table",
    base: DEFAULT_TABLE,
    scene: tableScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      columns: s.columns.map((c: any) => ({ ...c, header: longName(c.header) })),
      rows: s.rows.map((r: any[]) =>
        r.map((v, i) => (i === 0 ? longName(String(v)) : typeof v === "number" ? scaleNum(v) : v)),
      ),
    }),
  },
  {
    name: "agenda",
    base: C.DEFAULT_AGENDA,
    scene: agendaScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 14, 18]),
      style: pick(["boxed", "flat", "plain"]),
      current: pick([s.current, null, s.chapters[s.chapters.length - 1]?.title ?? null]),
      chapters: s.chapters.map((c: any) => ({ ...c, title: longName(c.title) })),
    }),
  },
  {
    name: "process",
    base: C.DEFAULT_PROCESS_FLOW,
    scene: processFlowScene,
    mutate: (s) => ({
      ...s,
      ...size(s),
      fontSize: pick([undefined, 8, 12, 14, 18]),
      numbered: pick([true, false]),
      showRowTitles: pick([true, false]),
      striping: pick(["none", "rows", "columns"]),
      current: pick([null, s.steps[1].label]),
      steps: s.steps.map((x: any) => ({ ...x, label: rnd() < 0.2 ? longName(x.label) : x.label })),
      groups: s.groups.map((g: any) => ({
        ...g,
        label: rnd() < 0.2 ? longName(g.label) : g.label,
      })),
      rows: s.rows.map((r: any) => ({ ...r, title: rnd() < 0.2 ? longName(r.title) : r.title })),
    }),
  },
  {
    name: "sankey",
    base: DEFAULT_SANKEY,
    scene: sankeyScene,
    mutate: (s) => {
      const name = new Map<string, string>();
      const rename = (n: string) => (name.has(n) ? name.get(n)! : (name.set(n, longName(n)), name.get(n)!));
      return {
        ...s,
        ...size(s),
        unitSuffix: pick([s.unitSuffix, "", "m"]),
        links: s.links
          .filter(() => rnd() > 0.1)
          .map((l: any) => ({ source: rename(l.source), target: rename(l.target), value: scaleNum(l.value) })),
      };
    },
  },
];
