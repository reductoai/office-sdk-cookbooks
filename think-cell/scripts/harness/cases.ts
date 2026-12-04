// Perturbed variants of every demo component: data scale, label lengths, options, frame size and font size.
import * as C from "../../src/core/components/index.ts";
import { renderAgenda } from "../../src/core/components/agenda.ts";
import { renderBubble } from "../../src/core/components/bubble.ts";
import { renderGantt } from "../../src/core/components/gantt.ts";
import { DEFAULT_TABLE, renderTable } from "../../src/core/components/table.ts";
import { renderMekko } from "../../src/core/components/mekko.ts";
import { renderPie } from "../../src/core/components/pie.ts";
import { renderProcessFlow } from "../../src/core/components/process-flow.ts";
import { renderStackedColumn } from "../../src/core/components/stacked-column.ts";
import { renderTornado, renderButterfly } from "../../src/core/components/tornado.ts";
import { renderWaterfall } from "../../src/core/components/waterfall.ts";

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
  render: (slide: any, s: any) => unknown;
  mutate: (s: any) => any;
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
  render: (slide, s) => renderStackedColumn(slide, s),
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

export const cases: Case[] = [
  sc(FLOWS, "negative"),
  sc(withSeriesCagr(C.DEFAULT_STACKED_COLUMN), "series-cagr"),
  sc(withSeriesCagr(C.DEFAULT_AREA_CHART), "area-cagr"),
  sc(C.DEFAULT_STACKED_COLUMN, "stacked"),
  sc(C.DEFAULT_CLUSTERED_COLUMN, "clustered"),
  sc(C.DEFAULT_STACKED_BAR, "bar"),
  sc(C.DEFAULT_LINE_CHART, "line"),
  sc(C.DEFAULT_COMBO_CHART, "combo"),
  sc(C.DEFAULT_AREA_CHART, "area"),
  sc(C.DEFAULT_AREA_100_CHART, "area100"),
  sc({ ...C.DEFAULT_STACKED_COLUMN, layout: "100%" }, "100%"),
  sc(C.DEFAULT_FOOTBALL_FIELD, "football"),
  sc(withNet(C.DEFAULT_STACKED_COLUMN, "step"), "net"),
  sc(withTable(C.DEFAULT_STACKED_COLUMN), "table-row"),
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
    render: renderWaterfall,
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
    name: "mekko",
    base: C.DEFAULT_MEKKO,
    render: renderMekko,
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
    render: renderPie,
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
    render: renderBubble,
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
    render: renderBubble,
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
    render: (slide, s) =>
      s.mode === "butterfly" ? renderButterfly(slide, s) : renderTornado(slide, s),
    mutate: (s) => ({
      ...s,
      ...size(s),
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
    render: renderGantt,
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
    render: renderTable,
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
    render: renderAgenda,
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
    render: renderProcessFlow,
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
];
