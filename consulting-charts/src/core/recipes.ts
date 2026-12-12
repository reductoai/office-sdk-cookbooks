import { plot, bars, line, points, interval } from "./plot.ts";
import type { ChartSpec, SpecState } from "./spec.ts";
import { validateChartSpec } from "./validate.ts";

function builder<K extends "heatmap" | "bump" | "boxPlot" | "smallMultiples" | "treemap" | "funnel">(kind: K) {
  return (state: SpecState<K>) => {
    const chart = { kind, state } as Extract<ChartSpec, { kind: K }>;
    const result = validateChartSpec(chart);
    if (!result.ok) throw new Error(result.errors.join("\n"));
    return chart;
  };
}
export const heatmap = builder("heatmap");
export const bump = builder("bump");
export const boxPlot = builder("boxPlot");
export const funnel = builder("funnel");
export const treemap = builder("treemap");
export const smallMultiples = builder("smallMultiples");

type Pair = { label: string; before: number; after: number; color?: string };
type Comparison = {
  data: readonly Pair[];
  names?: readonly [string, string];
  unitPrefix?: string;
  unitSuffix?: string;
};
export function dumbbell({
  data,
  names = ["Before", "After"],
  colors,
  ...format
}: Comparison & { colors?: readonly [string, string] }) {
  return plot({
    ...format,
    data,
    x: "label",
    orientation: "bar",
    valueAxis: true,
    legendPosition: "bottom",
    layers: [
      interval("before", "after", { color: "#88968F", caps: false }),
      points("before", { name: names[0], color: colors?.[0] }),
      points("after", { name: names[1], color: colors?.[1] }),
    ],
  });
}
export function slopegraph({ data, names = ["Before", "After"], ...format }: Comparison) {
  if (names[0] === names[1]) throw new Error("Slopegraph endpoints need distinct names");
  return plot({
    ...format,
    valueAxis: false,
    legendPosition: "series",
    layers: data.map((r) =>
      line(
        [
          { x: names[0], y: r.before },
          { x: names[1], y: r.after },
        ],
        { name: r.label, color: r.color, marker: "circle", labels: "all" },
      ),
    ),
  });
}
export function pareto({
  data,
  colors,
  ...format
}: {
  data: readonly { label: string; value: number }[];
  colors?: readonly [string, string];
  unitPrefix?: string;
  unitSuffix?: string;
}) {
  const total = data.reduce((a, b) => a + b.value, 0);
  if (!Number.isFinite(total) || total <= 0 || data.some((r) => r.value < 0))
    throw new Error("Pareto requires nonnegative values with a positive sum");
  let running = 0;
  const rows = [...data]
    .sort((a, b) => b.value - a.value)
    .map((r) => ({ ...r, cumulative: ((running += r.value) / total) * 100 }));
  return plot({
    ...format,
    data: rows,
    x: "label",
    secondaryAxisMin: 0,
    secondaryAxisMax: 100,
    secondaryUnit: { suffix: "%", decimals: 0 },
    valueAxis: true,
    legendPosition: "bottom",
    showTotals: false,
    layers: [
      bars("value", { name: "Value", color: colors?.[0] }),
      line("cumulative", { name: "Cumulative", axis: "secondary", marker: "circle", color: colors?.[1] }),
    ],
  });
}
