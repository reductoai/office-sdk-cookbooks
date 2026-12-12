import type { CustomLayer } from "./chart/layers.ts";
import type {
  CagrArrowSpec,
  LevelDiffArrowSpec,
  SeriesSpec,
  ReferenceLine,
  Callout,
  AverageLine,
} from "./components/column-state.ts";
import { PALETTES, type PaletteKey } from "./components/shared.ts";
import type { ChartSpec, SpecState } from "./spec.ts";
import { validateChartSpec } from "./validate.ts";

type Style = { name?: string; color?: string };
type LineStyle = Style & Pick<SeriesSpec, "marker" | "axis" | "lineStyle" | "labels">;
type Annotation =
  | { kind: "average"; spec: AverageLine }
  | { kind: "reference"; spec: ReferenceLine }
  | { kind: "callout"; spec: Callout }
  | { kind: "difference"; spec: Pick<LevelDiffArrowSpec, "from" | "to" | "mode"> }
  | { kind: "cagr"; spec: Pick<CagrArrowSpec, "from" | "to" | "years" | "caption"> };

type SharedLayer<Field extends string = string> =
  | ({ kind: "bars" | "area"; y: Field } & Style)
  | ({ kind: "line"; y: Field } & LineStyle)
  | { kind: "interval"; from: Field; to: Field; weight?: number; color?: string; caps?: boolean }
  | ({ kind: "net" | "table"; y: Field } & Style & Pick<SeriesSpec, "netJoin" | "unit">)
  | Annotation;

type Category = string | number;
type Datum = { x: Category; y: number | null };
type BoundSeries = { kind: "bound"; type: "bars" | "area" | "line"; values: Datum[]; style: LineStyle; field: string };
type Fields<T> = { x: keyof T & string; y: NumericKey<T> };

/** Each series can read the plot's rows, or bind its own rows and join by category. */
function seriesBuilder<K extends "bars" | "line" | "area", S extends LineStyle>(kind: K, defaults: LineStyle = {}) {
  function build<F extends string>(field: F, style?: S): { kind: K; y: F } & S;
  function build(data: readonly Datum[], style?: S): BoundSeries;
  function build<T extends object>(data: readonly T[], options: Fields<T> & S): BoundSeries;
  function build(
    input: string | readonly object[],
    options: LineStyle & { x?: string; y?: string } = {},
  ): BoundSeries | ({ kind: K; y: string } & LineStyle) {
    if (typeof input === "string") return { ...defaults, ...options, kind, y: input };
    const { x = "x", y = "y", ...style } = options;
    const values = input.map((row, i) => {
      const fields = row as Record<string, unknown>;
      return { x: category(fields[x], x, i), y: numberAt(fields[y], y, i) };
    });
    return { kind: "bound" as const, type: kind, values, field: y, style: { ...defaults, ...style } };
  }
  return build;
}
export const bars = seriesBuilder<"bars", Style>("bars");
export const area = seriesBuilder<"area", Style>("area");
export const line = seriesBuilder<"line", LineStyle>("line");
export const points = seriesBuilder<"line", Omit<LineStyle, "lineStyle">>("line", {
  marker: "circle",
  lineStyle: "none",
});

export const netLine = <F extends string>(y: F, options: Style & Pick<SeriesSpec, "netJoin"> = {}) =>
  ({ kind: "net", y, ...options }) as const;
export const tableRow = <F extends string>(y: F, options: Style & Pick<SeriesSpec, "unit"> = {}) =>
  ({ kind: "table", y, ...options }) as const;
export const averageLine = (spec: AverageLine = {}) => ({ kind: "average", spec }) as const;
export const callout = (category: Category, series: string, text: string, color?: string) =>
  ({ kind: "callout", spec: { category: String(category), series, text, color } }) as const;
export const interval = <F extends string>(
  from: F,
  to: F,
  style: { color?: string; weight?: number; caps?: boolean } = {},
) => ({ ...style, kind: "interval", from, to }) as const;
export const referenceLine = (value: number, style: Omit<ReferenceLine, "value"> = {}) =>
  ({ kind: "reference", spec: { ...style, value } }) as const;
export const differenceArrow = (from: Category, to: Category, mode: "delta" | "percent" = "delta") =>
  ({ kind: "difference", spec: { from: String(from), to: String(to), mode } }) as const;
export const cagrArrow = (from: Category, to: Category, style: Pick<CagrArrowSpec, "years" | "caption"> = {}) =>
  ({ kind: "cagr", spec: { ...style, from: String(from), to: String(to) } }) as const;

type Cartesian = SpecState<"stackedColumn">;
type PlotOptions = Pick<
  Cartesian,
  | "categoryOrder"
  | "segmentOrder"
  | "dateAxis"
  | "secondaryAxisMin"
  | "secondaryAxisMax"
  | "layout"
  | "orientation"
  | "widthPt"
  | "heightPt"
  | "fontSize"
  | "locale"
  | "grouping"
  | "valueAxis"
  | "secondaryUnit"
  | "axisMin"
  | "axisMax"
  | "gridlines"
  | "legendPosition"
  | "segmentLabels"
  | "showTotals"
  | "unitPrefix"
  | "unitSuffix"
  | "decimals"
>;
type NumericKey<T> = { [K in keyof T]-?: T[K] extends number | null ? K : never }[keyof T] & string;
type PlotInput<T, Extra = never> = PlotOptions & { palette?: PaletteKey } & (
    | { data: readonly T[]; x: keyof T & string; layers: readonly (SharedLayer<NumericKey<T>> | BoundSeries | Extra)[] }
    | { data?: never; x?: never; layers: readonly (BoundSeries | Annotation | Extra)[] }
  );
export type Layer<Field extends string = string> = SharedLayer<Field> | BoundSeries | CustomLayer;
export type Plot<T = object> = PlotInput<T, CustomLayer>;
type EditablePlot = Extract<ChartSpec, { kind: "stackedColumn" }>;
/** Functions stay local. Only plots made entirely of built-ins are serialisable chart specs. */
export type Composition = { kind: "composition"; spec: EditablePlot; layers: readonly CustomLayer[] };

function category(value: unknown, field: string, i: number): string {
  if ((typeof value !== "string" || !value.trim()) && !Number.isFinite(value))
    throw new Error(`Invalid category ${field} at row ${i + 1}`);
  return String(value);
}
function numberAt(value: unknown, field: string, i: number) {
  if (value === null || (typeof value === "number" && Number.isFinite(value))) return value;
  throw new Error(`Expected a number or null for ${field} at row ${i + 1}`);
}

function checked<T extends ChartSpec>(spec: T): T {
  const result = validateChartSpec(spec);
  if (!result.ok) throw new Error(result.errors.join("\n"));
  return spec;
}

/** Compose annotations before measurement, so the chart can reserve space and place labels together. */
export function annotate<S extends Extract<ChartSpec, { kind: "waterfall" | "stackedColumn" }>>(
  chart: S,
  ...annotations: Annotation[]
): Extract<ChartSpec, { kind: S["kind"] }> {
  const result = structuredClone(chart);
  for (const a of annotations) {
    if (a.kind === "average") {
      if (result.kind !== "stackedColumn") throw new Error("Use averageLine on a Cartesian plot");
      (result.state.averageLines ??= []).push(a.spec);
    } else if (a.kind === "reference") {
      if (result.kind === "waterfall" && (a.spec.axis || a.spec.extend !== undefined || result.state.valueLine))
        throw new Error("Waterfalls support one reference line on the existing scale");
      if (result.kind === "stackedColumn" && result.state.valueLine) (result.state.referenceLines ??= []).push(a.spec);
      else result.state.valueLine = a.spec;
    } else if (a.kind === "callout") {
      if (result.kind !== "stackedColumn") throw new Error("Callouts require a Cartesian series");
      (result.state.callouts ??= []).push(a.spec);
    } else if (a.kind === "cagr") {
      (result.state.cagrArrows ??= []).push(a.spec);
    } else if (result.kind === "waterfall") {
      (result.state.arrows ??= []).push(a.spec);
    } else {
      if (result.state.area || !result.state.series.some((s) => !s.type || s.type === "column"))
        throw new Error("Difference arrows require bars or a waterfall");
      (result.state.diffArrows ??= []).push(a.spec);
    }
  }
  return checked(result) as Extract<ChartSpec, { kind: S["kind"] }>;
}

/** Built-ins persist as editable Office specs. Custom contributions join the same layout at compile time. */
export function plot<T extends object>(input: PlotInput<T>): EditablePlot;
export function plot<T extends object>(input: PlotInput<T, CustomLayer>): EditablePlot | Composition;
export function plot<T extends object>(input: PlotInput<T, CustomLayer>): EditablePlot | Composition {
  const { data, x, layers, palette = "navy", ...options } = input;
  const annotations: Annotation[] = [];
  const custom: CustomLayer[] = [];
  const series: SeriesSpec[] = [];
  // Reuse explicit point/line series for intervals regardless of declaration order.
  const endpoints = new Map<string, string>();
  for (const layer of layers) {
    if (layer.kind === "line") endpoints.set(layer.y, layer.name ?? layer.y);
  }
  const errorBars: NonNullable<Cartesian["errorBars"]> = [];
  if (!Object.hasOwn(PALETTES, palette)) throw new Error(`Unknown palette: ${palette}`);
  const colors = PALETTES[palette].series;
  const color = () => colors[series.length % colors.length]!;
  const categories = new Set<string>();
  const shared = data?.map((row, i) => category(row[x!], x!, i)) ?? [];
  const joined = layers.some((l) => l.kind === "bound");
  if (joined && new Set(shared).size !== shared.length) throw new Error("Joining series requires unique categories");
  shared.forEach((c) => categories.add(c));
  const sources: ((label: string, index: number) => number | null)[] = [];
  const read = (field: NumericKey<T>) => {
    if (!data) throw new Error(`No shared data for field "${field}"`);
    const values = data.map((row, i) => numberAt(row[field], field, i));
    return (_label: string, i: number) => values[i] ?? null;
  };
  let hasBars = false,
    hasAreas = false;
  function add(kind: "bars" | "area" | "line", field: string, style: LineStyle, source: (typeof sources)[number]) {
    hasBars ||= kind === "bars";
    hasAreas ||= kind === "area";
    sources.push(source);
    series.push({
      ...style,
      name: style.name ?? field,
      color: style.color ?? color(),
      type: kind === "line" ? "line" : "column",
    });
  }
  for (const l of layers) {
    switch (l.kind) {
      case "custom":
        custom.push(l);
        break;
      case "bound": {
        const byCategory = new Map<string, number | null>();
        for (const { x, y } of l.values) {
          const label = String(x);
          if (byCategory.has(label)) throw new Error(`Duplicate category "${label}" in ${l.style.name ?? l.field}`);
          categories.add(label);
          byCategory.set(label, y);
        }
        const base =
          l.field === "y"
            ? l.style.lineStyle === "none"
              ? "Points"
              : l.type[0]!.toUpperCase() + l.type.slice(1)
            : l.field;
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
        series.push({ ...style, type: kind, name: style.name ?? y, color: style.color ?? color() });
        break;
      }
      case "interval": {
        const { from, to, weight } = l;
        if (from === to || (weight !== undefined && !(weight > 0)))
          throw new Error("Intervals need distinct fields and positive weight");
        const fill = l.color ?? color();
        const linked = endpoints.has(from) && endpoints.has(to);
        for (const field of [from, to]) {
          if (endpoints.has(field)) continue;
          add("line", field, { color: fill, lineStyle: "none", labels: "all" }, read(field));
          endpoints.set(field, field);
        }
        errorBars.push({
          from: endpoints.get(from)!,
          to: endpoints.get(to)!,
          weight,
          color: fill,
          caps: l.caps ?? (linked && !weight ? false : undefined),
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
      default:
        throw new Error("Unknown plot layer");
    }
  }
  if (!series.some((s) => s.type !== "table")) throw new Error("Include at least one plotted series");
  if (hasAreas && series.some((s) => s.type === "table" || s.type === "net"))
    throw new Error("Net lines and table rows require columns");
  if (options.orientation === "bar" && series.some((s) => s.type === "table"))
    throw new Error("Table rows require a vertical plot");
  if (hasAreas && (options.orientation === "bar" || options.layout === "clustered" || hasBars))
    throw new Error("Areas require vertical stacked or 100% layout without bars");
  const rows = (joined ? [...categories] : shared).map((label, i) => ({
    label,
    values: sources.map((get) => get(label, i)),
  }));
  const spec = annotate(
    {
      kind: "stackedColumn",
      state: { ...options, series, columns: rows, errorBars, area: hasAreas },
    },
    ...annotations,
  );
  return custom.length ? { kind: "composition", spec, layers: custom } : spec;
}
