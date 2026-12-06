# bubble: Bubble 2×2 Strategic Matrix / Scatter

Best for: Growth-share portfolios, competitive positioning, initiative prioritization; kind scatter plots two measures without sizes.

What it can show:

- 2×2 quadrant dividers
- Corner quadrant labels
- Area-proportional bubbles
- Group legend
- Scatter markers, a shape per group

## Fields

The spec is `{ kind: "bubble", state }`. `state` takes the fields of `BubbleMatrixState` and of `ChartCommon`. `points` must be given; every other field is optional in a spec, whatever the schema below says, and falls back to the default look. These are the schemas the spec is checked against:

```ts
const BubblePoint = z.strictObject({
  label: z.string(),
  x: z.number(),
  y: z.number(),
  /**
   * What the bubble's area stands for; required, above 0, on a bubble chart. A scatter draws equal markers and may
   * leave it out (its trendline then weights every point alike).
   */
  size: z.number().optional(),
  /** Group name mapped to a series color. */
  group: z.string(),
});

/** A partition end inside the plot: an [x, y] value pair, or a point's label so the end follows that point. */
const PartitionEnd = z.union([z.tuple([z.number(), z.number()]), z.string()]);

const ValuePair = z.tuple([z.number(), z.number()]);

/** A line across the plot (y values at its left and right ends, or x values at its bottom and top), or between two ends. */
const Partition = z.union([
  z.strictObject({ y: ValuePair }),
  z.strictObject({ x: ValuePair }),
  z.strictObject({ from: PartitionEnd, to: PartitionEnd }),
]);

const QuadrantLabels = z.strictObject({
  topLeft: z.string().optional(),
  topRight: z.string().optional(),
  bottomLeft: z.string().optional(),
  bottomRight: z.string().optional(),
});

const BubbleMatrixState = z.strictObject({
  /** What a bubble's size scales: its area (default) or its diameter. */
  sizeMeasure: z.enum(["area", "diameter"]).optional(),
  /** Labels of points drawn in front of the others. */
  front: z.array(z.string()).optional(),
  /** Group names left out of the legend. */
  legendHidden: z.array(z.string()).optional(),
  /** Label font size in points (14 by default). */
  fontSize: z.number().optional(),
  widthPt: z.number(),
  heightPt: z.number(),
  xAxisTitle: z.string(),
  yAxisTitle: z.string(),
  xPrefix: z.string().optional(),
  xSuffix: z.string().optional(),
  yPrefix: z.string().optional(),
  ySuffix: z.string().optional(),
  sizePrefix: z.string().optional(),
  sizeSuffix: z.string().optional(),
  /** What bubble area stands for, shown in the size legend (e.g. "ARR ($M)"). */
  sizeTitle: z.string().optional(),
  /** The size legend's sample value, drawn to scale; null hides it (defaults to a round value near the largest). */
  sizeLegend: z.number().nullable().optional(),
  /** Optional explicit quadrant split thresholds (defaults to midpoint of data). */
  xSplit: z.number().optional(),
  ySplit: z.number().optional(),
  quadrants: QuadrantLabels.optional(),
  /** Partition lines across the plot, each tilted by its two end values. */
  partitions: z.array(Partition).optional(),
  /** "scatter": a scatter chart, equal markers with a shape per group and no size key. */
  kind: z.enum(["bubble", "scatter"]).optional(),
  /** A logarithmic scale per axis: decades evenly spaced, points at or below 0 hidden. */
  xLog: z.boolean().optional(),
  yLog: z.boolean().optional(),
  /** Gridlines: light rules across the plot at the value (horizontal) or x (vertical) ticks. */
  gridlines: z.enum(["horizontal", "vertical", "both"]).optional(),
  /** The side the value-axis tick labels stand on, left by default. */
  yLabelSide: z.enum(["left", "right"]).optional(),
  /** Fixed value-axis ends; one left out stays automatic, and dropping both fits the scale to the data. */
  yMin: z.number().optional(),
  yMax: z.number().optional(),
  /** Fixed x-axis ends, as yMin and yMax: one left out stays automatic, and dropping both fits the scale to the data. */
  xMin: z.number().optional(),
  xMax: z.number().optional(),
  /** A value-axis break: values from `from` to `to` share a short gap, so an outlier stays on the plot. */
  yBreak: z.strictObject({ from: z.number(), to: z.number() }).optional(),
  /** Draws a trendline: least squares with each point weighted by its bubble size. */
  trendline: z.boolean().optional(),
  /** Bubble size as a percent of Office's default (87 by default). */
  bubbleScale: z.number().optional(),
  /** The series legend; shown by default only when there is more than one group. */
  legend: z.boolean().optional(),
  groups: z.array(
    z.strictObject({
      name: z.string(),
      color: z.string(),
      marker: MarkerShape.exclude(["none"]).optional(),
    }),
  ),
  points: z.array(BubblePoint),
  datasheet: Datasheet.optional(),
});

// The series records live here, not in lines.ts, which imports this file: a schema is a value, so the cycle would
// read one before it is defined. lines.ts re-exports them.
const MarkerShape = z.enum(["none", "circle", "square", "diamond", "triangle"]);

/** The block the chart reads, 0-based and inclusive, with its header in row `r1`. */
const SheetRange = z.strictObject({
  sheet: z.number(),
  r1: z.number(),
  c1: z.number(),
  r2: z.number(),
  c2: z.number(),
});

/** The chart's block in its workbook; `id` names a copy in browser storage from before decks carried the workbook. */
const Datasheet = z.strictObject({ id: z.string().optional(), range: SheetRange });

/** Fields every chart state takes besides its own. */
const ChartCommon = z.strictObject({
  /**
   * The BCP 47 locale of every number and date the chart prints, such as "en-GB", "de-DE" or "fr-FR". Numbers take
   * its decimal mark and thousands grouping ("1,234.5" in en-US, "1.234,5" in de-DE, "1 234,5" in fr-FR) around the
   * chart's own prefix and suffix; dates, a Gantt's milestone, bar, today and date line captions, show the day and
   * abbreviated month name ("1 Mar" in en-GB, "Mar 1" in en-US, with the year only when the timeline spans more
   * than one) and its calendar's month names. Default "en-US".
   */
  locale: z.string().optional(),
  /** Group thousands as the locale does ("12,345"); false prints "12345". Default true. */
  grouping: z.boolean().optional(),
});
```

## Sample

The bundle exports this sample's state as `DEFAULT_BUBBLE_MATRIX`. As a spec:

```json
{"kind":"bubble","state":{"widthPt":864,"heightPt":392,"xAxisTitle":"Relative Market Share (x)","yAxisTitle":"Annual Market Growth (%)","xSuffix":"x","ySuffix":"%","sizePrefix":"$","sizeSuffix":"M","sizeTitle":"ARR ($M)","xSplit":1,"ySplit":15,"quadrants":{"topLeft":"Question Marks","topRight":"Stars","bottomLeft":"Dogs","bottomRight":"Cash Cows"},"groups":[{"name":"AI & Data","color":"#1F5FD6"},{"name":"Core Cloud","color":"#8DB8F2"},{"name":"Legacy On-Prem","color":"#D0D0D0"}],"points":[{"label":"AI Copilot","x":1.45,"y":34,"size":180,"group":"AI & Data"},{"label":"Data Mesh","x":0.62,"y":28,"size":95,"group":"AI & Data"},{"label":"Core ERP","x":1.72,"y":8,"size":320,"group":"Core Cloud"},{"label":"Cloud CRM","x":1.25,"y":19,"size":210,"group":"Core Cloud"},{"label":"Workflow","x":0.85,"y":18,"size":70,"group":"Core Cloud"},{"label":"On-Prem DB","x":0.48,"y":4,"size":140,"group":"Legacy On-Prem"}]}}
```

More sample states of this kind, also exported: `DEFAULT_SCATTER`.
