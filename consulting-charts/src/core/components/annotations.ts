import {
  type Candidate,
  type Mark,
  COLORS,
  SPACE,
  STROKE,
  around,
  bottom,
  em,
  labelShapes,
  measure,
  rectAt,
  right,
} from "../chart/index.ts";
import type { LayerDefinition } from "../chart/layers.ts";
import type { StackedColumnState, ReferenceLine } from "./column-state.ts";

function rule(vl: ReferenceLine, index: number, horizontal: boolean, column: boolean): LayerDefinition {
  const id = index ? "value-line:" + index : "value-line";
  return {
    phase: "annotation",
    domains: vl.extend ? { [vl.axis ?? "primary"]: [vl.value] } : {},
    layout({ plot, scale, fontSize }) {
      const s = scale(vl.axis);
      if (vl.value < s.min || vl.value > s.max) return {};
      const at = s.map(vl.value);
      const color = vl.color ?? COLORS.ink;
      const marks: Mark[] = [
        {
          kind: "line",
          role: "value-line",
          key: id,
          seg: horizontal
            ? [
                { x: at, y: plot.top },
                { x: at, y: bottom(plot) },
              ]
            : [
                { x: plot.left, y: at },
                { x: right(plot), y: at },
              ],
          stroke: { color, weight: STROKE.axis, dash: "dash" },
          breaks: true,
        },
      ];
      if (!vl.label) return { marks };
      const m = measure(vl.label, { size: fontSize });
      const pad = em(fontSize, SPACE.pad);
      const box = (left: number, top: number, cost: number, align: Candidate["align"] = "center"): Candidate => ({
        box: rectAt(left, top, m.width, m.height),
        text: m,
        align,
        cost,
      });
      const candidates = horizontal
        ? [
            box(at - m.width / 2, plot.top - pad - m.height, 0),
            box(at + pad, plot.top, pad, "left"),
            box(at - pad - m.width, plot.top, pad, "right"),
          ]
        : [
            box(right(plot) - m.width, at - pad - m.height, 0, "right"),
            box(right(plot) - m.width, at + pad, pad, "right"),
            box(plot.left, at - pad - m.height, 2 * pad, "left"),
            box(plot.left, at + pad, 2 * pad, "left"),
          ];
      return {
        marks,
        labels: [{ id, text: vl.label, key: id, ...(column ? { role: "value-line-label" } : {}), color, candidates }],
      };
    },
  };
}

export function annotations(state: StackedColumnState, column: boolean): LayerDefinition[] {
  const rules = [...(state.valueLine ? [state.valueLine] : []), ...(state.referenceLines ?? [])];
  for (const avg of state.averageLines ?? []) {
    const index = state.series.findIndex((s) => s.name === avg.series);
    const weight = state.series.findIndex((s) => s.name === avg.weightBy);
    const cols = state.series.flatMap((s, i) => (!s.type || s.type === "column" ? [i] : []));
    let total = 0,
      mass = 0;
    for (const c of state.columns) {
      const values = (index < 0 ? cols : [index]).map((i) => c.values[i]).filter((v) => v != null);
      const w = weight < 0 ? 1 : c.values[weight];
      if (!values.length || w == null || w <= 0) continue;
      total += values.reduce((a, b) => a + b, 0) * w;
      mass += w;
    }
    if (mass)
      rules.push({
        value: total / mass,
        label: avg.label ?? (avg.weightBy ? "Weighted average" : "Average"),
        color: avg.color,
        axis: state.series[index]?.axis,
        extend: true,
      });
  }
  const layers = rules.map((v, i) => rule(v, i, state.orientation === "bar", column));
  state.callouts?.forEach(({ category, series, text, color }, i) =>
    layers.push({
      phase: "annotation",
      layout({ anchor, frame, fontSize }) {
        const at = anchor(category, series);
        if (!at)
          return { dropped: [{ text, box: frame, reason: `Missing callout anchor for ${series} at ${category}` }] };
        const id = "callout:" + i;
        const r = em(fontSize, SPACE.pad);
        const fill = color ?? COLORS.ink;
        return {
          marks: [{ kind: "disc", role: "callout-point", key: id, disc: { ...at, r }, fill }],
          labels: [
            {
              id,
              key: id,
              text,
              role: "callout",
              priority: 1,
              color: fill,
              candidates: around({ ...at, r }, labelShapes(text, { size: fontSize }), frame, fontSize),
            },
          ],
        };
      },
    }),
  );
  return layers;
}
