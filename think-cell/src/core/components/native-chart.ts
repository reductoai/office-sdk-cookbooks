import type { groupFallback } from "@reductoai/pptx/components";

export type Slide = Parameters<Parameters<typeof groupFallback>[0]>[0];
export type Box = { left: number; top: number; width: number; height: number };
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
};

/** A native PowerPoint bar/column chart whose plot fills `plot` exactly, with axes hidden as think-cell does. */
export function addNativeBars(
  slide: Slide,
  plot: Box,
  categories: string[],
  series: NativeSeries[],
  opts: NativeBarOptions,
): void {
  const shape = slide.shapes.addChart({
    type: opts.type,
    categories,
    series: series.map((s) => ({ name: s.name, values: s.values })),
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
  valueAxis.minimum = opts.min;
  valueAxis.maximum = opts.max;
  valueAxis.majorGridlines.visible = false;
  if (opts.reverseValues) valueAxis.reversePlotOrder = true;
  if (opts.reverseCategories) categoryAxis.reversePlotOrder = true;
  valueAxis.visible = false;
  categoryAxis.visible = false;
  const stacked = opts.type.endsWith("Stacked");
  chart.series.items.forEach((ser, i) => {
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
    ser.gapWidth = opts.gapWidth;
    if (stacked) ser.overlap = 100;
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

/** A scatter marker's size in points. */
export const SCATTER_MARKER = 7;

/** A native PowerPoint bubble chart pinned to `plot`; Office scales the largest bubble to a quarter of the shorter side. */
export function addNativeBubbles(
  slide: Slide,
  plot: Box,
  series: BubbleSeries[],
  scale: { xMin: number; xMax: number; yMin: number; yMax: number },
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
    const color = series[i]?.color ?? "#1F5FD6";
    ser.format.line.clear();
    const marker = series[i]?.marker;
    if (!marker) {
      ser.format.fill.setSolidColor(color);
      return;
    }
    ser.markerStyle = marker;
    ser.markerSize = SCATTER_MARKER;
    ser.markerBackgroundColor = color;
    ser.markerForegroundColor = color;
  });
}
