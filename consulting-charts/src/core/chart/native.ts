import type { groupFallback } from "@reductoai/pptx/components";
import type { Rect } from "./geom.ts";
import { OFFICE } from "./theme.ts";

export type Slide = Parameters<Parameters<typeof groupFallback>[0]>[0];
/** A series for a native chart; a null color draws it with no fill (e.g. a waterfall's floating base). */
/** A series; `pointColors` overrides the fill per point, null for no fill. */
export type NativeSeries = {
  name: string;
  values: number[];
  color: string | null;
  pointColors?: (string | null)[];
};

/** The chart frame sits this far outside the plot, so the plot area can be pinned to an exact box. */
const CHART_INSET = 4;

export type NativeBarOptions = {
  type: "BarStacked" | "BarClustered" | "ColumnStacked" | "ColumnClustered";
  min: number;
  max: number;
  gapWidth: number;
  reverseCategories?: boolean;
  reverseValues?: boolean;
  /** Lines drawn over the bars (a combination chart), on the primary or the secondary axis. */
  lines?: NativeLineSeries[];
  secondary?: [number, number];
  interpolate?: boolean;
};

/** A native PowerPoint bar/column chart whose plot fills `plot` exactly, with its axes hidden. */
export function addNativeBars(
  slide: Slide,
  plot: Rect,
  categories: string[],
  series: NativeSeries[],
  opts: NativeBarOptions,
): void {
  const shape = slide.shapes.addChart({
    type: opts.type,
    categories,
    series: [
      ...series.map((s) => ({ name: s.name, values: s.values })),
      ...(opts.lines ?? []).map((s) => ({
        name: s.name,
        values: s.values,
        chartType: "Line" as const,
        ...(s.secondary ? { axisGroup: "Secondary" as const } : {}),
      })),
    ],
    legendPosition: "none",
    left: plot.left - CHART_INSET,
    top: plot.top - CHART_INSET,
    width: plot.width + CHART_INSET * 2,
    height: plot.height + CHART_INSET * 2,
  });
  const chart = shape.getChart();
  chart.format.fill.clear();
  chart.format.border.clear();
  chart.plotArea.format.fill.clear();
  chart.plotArea.format.border.clear();
  chart.plotArea.set({
    insideLeft: 0,
    insideTop: 0,
    insideWidth: plot.width,
    insideHeight: plot.height,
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
    if (i >= series.length) return styleLine(ser, opts.lines![i - series.length]!);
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
    // Office takes a whole gap width up to 500%.
    ser.gapWidth = Math.round(Math.min(500, Math.max(0, opts.gapWidth)));
    ser.overlap = stacked ? 100 : 0;
  });
}

export type BubbleSeries = {
  name: string;
  color: string;
  x: number[];
  y: number[];
  size: number[];
  /** A scatter series' marker; a bubble series leaves it unset. */
  marker?: "Circle" | "Square" | "Diamond" | "Triangle";
};


/** A native PowerPoint bubble chart pinned to `plot`; Office scales the largest bubble to a quarter of the shorter side. */
export function addNativeBubbles(
  slide: Slide,
  plot: Rect,
  series: BubbleSeries[],
  scale: { xMin: number; xMax: number; yMin: number; yMax: number; bubbleScale?: number },
): void {
  const scatter = series.some((s) => s.marker);
  const shape = slide.shapes.addChart({
    type: scatter ? "XYScatter" : "Bubble",
    series: series.map((s) => ({
      name: s.name,
      xValues: s.x,
      values: s.y,
      ...(scatter ? {} : { bubbleSizes: s.size }),
    })),
    legendPosition: "none",
    left: plot.left - CHART_INSET,
    top: plot.top - CHART_INSET,
    width: plot.width + CHART_INSET * 2,
    height: plot.height + CHART_INSET * 2,
  });
  const chart = shape.getChart();
  chart.format.fill.clear();
  chart.format.border.clear();
  chart.plotArea.format.fill.clear();
  chart.plotArea.format.border.clear();
  chart.plotArea.set({
    insideLeft: 0,
    insideTop: 0,
    insideWidth: plot.width,
    insideHeight: plot.height,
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
    if (scale.bubbleScale !== undefined && !scatter) ser.bubbleScale = scale.bubbleScale;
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

export type NativePie = {
  slices: { label: string; value: number; color: string }[];
  /** Hole diameter as a percent of the pie; 0 draws a pie. */
  hole: number;
  /** Where the first slice starts, in degrees clockwise from 12 o'clock. */
  firstAngle: number;
  /** The slice pulled out, and by what percent of the radius. */
  pulled?: { index: number; percent: number };
};

/** A native pie or doughnut filling `plot`, a square (Office shrinks an exploded pie to keep its pulled slice inside). */
export function addNativePie(slide: Slide, plot: Rect, pie: NativePie): void {
  const shape = slide.shapes.addChart({
    type: pie.hole > 0 ? "Doughnut" : "Pie",
    categories: pie.slices.map((s) => s.label),
    series: [{ name: "Share", values: pie.slices.map((s) => s.value) }],
    legendPosition: "none",
    left: plot.left - CHART_INSET,
    top: plot.top - CHART_INSET,
    width: plot.width + CHART_INSET * 2,
    height: plot.height + CHART_INSET * 2,
  });
  const chart = shape.getChart();
  chart.format.fill.clear();
  chart.format.border.clear();
  chart.plotArea.format.fill.clear();
  chart.plotArea.format.border.clear();
  chart.plotArea.set({ insideLeft: 0, insideTop: 0, insideWidth: plot.width, insideHeight: plot.height });
  const ser = chart.series.items[0]!;
  ser.firstSliceAngle = ((Math.round(pie.firstAngle) % 360) + 360) % 360;
  if (pie.hole > 0) ser.doughnutHoleSize = Math.min(90, Math.max(10, pie.hole));
  ser.points.items.forEach((p, i) => {
    if (i === pie.pulled?.index) p.explosion = pie.pulled.percent;
    p.format.fill.setSolidColor(pie.slices[i]!.color);
    p.format.border.clear();
  });
}

/** A series of a native line or area chart; null values are blank cells. */
export type NativeLineSeries = {
  name: string;
  values: (number | null)[];
  color: string;
  /** A stacked area (the chart's areas stack in series order); otherwise a line. */
  area?: boolean;
  secondary?: boolean;
  marker?: "None" | "Circle" | "Square" | "Diamond" | "Triangle";
  markerSize?: number;
  /** The line's weight; 0 draws markers only. */
  weight?: number;
  dash?: boolean;
  smooth?: boolean;
};

export type NativeLineOptions = {
  categories: string[];
  /** Numeric x values: the chart becomes an XY chart with lines, its x axis pinned to [xMin, xMax]. */
  x?: { values: number[]; min: number; max: number };
  /** Points sit on the plot's edges (areas) instead of in the middle of each category. */
  edges: boolean;
  primary: [number, number];
  secondary?: [number, number];
  /** Lines bridge blank cells. */
  interpolate?: boolean;
  /** A log10 primary axis. */
  log?: boolean;
};

const pin = (axis: { visible: boolean; minimum?: number; maximum?: number; majorGridlines: { visible: boolean } }, [min, max]: [number, number]) => {
  axis.minimum = min;
  axis.maximum = max;
  axis.visible = false;
  axis.majorGridlines.visible = false;
};

/** A native line, XY-line or stacked area chart whose plot fills `plot` exactly, axes hidden. */
export function addNativeLines(slide: Slide, plot: Rect, series: NativeLineSeries[], opts: NativeLineOptions): void {
  // PowerPoint needs a series on the primary axis: when every series is on the secondary, it is the only one.
  if (opts.secondary && series.every((s) => s.secondary)) {
    series = series.map((s) => ({ ...s, secondary: false }));
    opts = { ...opts, primary: opts.secondary, secondary: undefined };
  }
  const areas = series.some((s) => s.area);
  const shape = slide.shapes.addChart({
    type: areas ? "AreaStacked" : opts.x ? "XYScatterLines" : "Line",
    ...(opts.x ? {} : { categories: opts.categories }),
    series: series.map((s) => ({
      name: s.name,
      values: s.values,
      ...(opts.x ? { xValues: opts.x.values } : {}),
      ...(areas && !s.area ? { chartType: "Line" as const } : {}),
      ...(s.secondary ? { axisGroup: "Secondary" as const } : {}),
    })),
    legendPosition: "none",
    left: plot.left - CHART_INSET,
    top: plot.top - CHART_INSET,
    width: plot.width + CHART_INSET * 2,
    height: plot.height + CHART_INSET * 2,
  });
  const chart = shape.getChart();
  chart.displayBlanksAs = opts.interpolate ? "Interplotted" : "NotPlotted";
  chart.format.fill.clear();
  chart.format.border.clear();
  chart.plotArea.format.fill.clear();
  chart.plotArea.format.border.clear();
  chart.plotArea.set({ insideLeft: 0, insideTop: 0, insideWidth: plot.width, insideHeight: plot.height });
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
    const s = series[i]!;
    if (!s.area) return styleLine(ser, s);
    ser.format.fill.setSolidColor(s.color);
    ser.format.line.clear();
  });
}

type ChartSeries = ReturnType<ReturnType<Slide["shapes"]["addChart"]>["getChart"]>["series"]["items"][number];

function styleLine(ser: ChartSeries, s: NativeLineSeries) {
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
