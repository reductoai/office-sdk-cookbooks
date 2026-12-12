import type { Pt, Rect } from "./geom.ts";
import type { LabelSpec } from "./labels.ts";
import type { Guide } from "./layout.ts";
import type { OverlayContext } from "./overlay.ts";
import type { Scale } from "./scale.ts";
import type { Dropped, Mark } from "./scene.ts";

export type ValueAxis = "primary" | "secondary";
type Domains = Partial<Record<ValueAxis, readonly number[]>>;
export type LayerContext = OverlayContext & {
  categories: readonly string[];
  horizontal: boolean;
  /** Project a category and raw value through the final axis, in slide points. */
  point(category: string, value: number, axis?: ValueAxis): Pt;
  scale(axis?: ValueAxis): Scale;
};
export type Anchor = { series: string; category: string; at: Pt };
export type LayerOutput = { marks?: Mark[]; labels?: LabelSpec[]; anchors?: Anchor[]; dropped?: Dropped[] };
export type LayerDefinition = {
  /** Raw values contributed before ticks, axes and guide sizes are resolved. */
  domains?: Domains;
  guides?: readonly Guide[];
  /** Annotations can consume anchors from any data layer, even one declared later. */
  phase?: "data" | "annotation";
  layout(context: LayerContext): LayerOutput;
};

export function layer(definition: LayerDefinition) {
  return { ...definition, kind: "custom" as const };
}
export type CustomLayer = ReturnType<typeof layer>;

type Coordinates = {
  plot: Rect;
  primary: Scale;
  secondary: Scale | null;
  centre(i: number): number;
  anchor: OverlayContext["anchor"];
};

/** One plan per render. Data, guides, geometry and label candidates share the same category order. */
export function planLayers(
  categories: string[],
  horizontal: boolean,
  frame: Rect,
  fontSize: number,
  layers: readonly LayerDefinition[],
) {
  const domain = (axis: ValueAxis) => {
    const values = layers.flatMap((l) => l.domains?.[axis] ?? []);
    if (values.some((v) => !Number.isFinite(v))) throw new Error(`Invalid ${axis} domain value`);
    return values;
  };
  const primary = domain("primary");
  const secondary = domain("secondary");
  const ordered = [
    ...layers.filter((l) => l.phase !== "annotation"),
    ...layers.filter((l) => l.phase === "annotation"),
  ];
  const guides = ordered.flatMap((l) => l.guides ?? []);
  const indexes = new Map<string, number>();
  categories.forEach((c, i) => {
    if (!indexes.has(c)) indexes.set(c, i);
  });

  function layout(coords: Coordinates, slots: Rect[]) {
    const anchors = new Map<string, Map<string, Pt>>();
    const anchor = (category: string, series?: string) =>
      (series && anchors.get(series)?.get(category)) || coords.anchor(category, series);
    const scale = (axis: ValueAxis = "primary") => {
      const s = coords[axis];
      if (!s) throw new Error(`No ${axis} scale. Contribute values to domains.${axis} first.`);
      return s;
    };
    const point = (category: string, value: number, axis?: ValueAxis) => {
      const i = indexes.get(category);
      if (i === undefined) throw new Error(`Unknown category "${category}"`);
      if (!Number.isFinite(value)) throw new Error("Layer values must be finite");
      const u = coords.centre(i),
        v = scale(axis).map(value);
      return horizontal ? { x: v, y: u } : { x: u, y: v };
    };
    const marks: Mark[] = [],
      labels: LabelSpec[] = [],
      dropped: Dropped[] = [];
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
        slots: slots.slice(offset, end),
      });
      offset = end;
      marks.push(...(out.marks ?? []));
      labels.push(...(out.labels ?? []));
      dropped.push(...(out.dropped ?? []));
      for (const a of out.anchors ?? []) {
        if (!indexes.has(a.category)) throw new Error(`Unknown category "${a.category}"`);
        if (anchor(a.category, a.series)) throw new Error(`Duplicate anchor for ${a.series} at ${a.category}`);
        if (!anchors.has(a.series)) anchors.set(a.series, new Map());
        anchors.get(a.series)!.set(a.category, a.at);
      }
    }
    return { marks, labels, dropped };
  }
  return { primary, secondary, guides, layout };
}
