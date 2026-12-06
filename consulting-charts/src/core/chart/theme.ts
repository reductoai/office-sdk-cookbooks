// Every layout number the charts use. Sizes marked "em" scale with the chart's font size.

/** Line pitch of one text line, in em; also what the engine draws. */
export const LINE_HEIGHT = 1.2;

export const COLORS = {
  ink: "#000000",
  /** Quadrant names and other secondary text. */
  muted: "#7F7F7F",
  onDark: "#FFFFFF",
  fallback: "#BFBFBF",
  /** Pale rules that text may cross: a time grid. */
  grid: "#D9D9D9",
  /** A shaded range behind marks. */
  shade: "#EDEDED",
  paper: "#FFFFFF",
  /** Rules between table rows and process-flow rows. */
  hairline: "#BFBFBF",
} as const;

/**
 * A rating's block arrow, from negative to positive: its colour, and the degrees it turns clockwise from pointing
 * right (down, down-right, right, up-right, up).
 */
export const RATING = {
  negative: { color: "#C00000", angle: 90 },
  "medium-low": { color: "#EB8A8A", angle: 45 },
  neutral: { color: "#F2B134", angle: 0 },
  "medium-high": { color: "#8CC46E", angle: 315 },
  positive: { color: "#3A9A3A", angle: 270 },
} as const;

/** Mixes `hex` with white; `t` is the share of `hex`. */
export function tint(hex: string, t: number): string {
  const n = Number.parseInt(hex.replace("#", ""), 16);
  const ch = (shift: number) => Math.round(255 - (255 - ((n >> shift) & 255)) * t);
  return (
    "#" +
    [16, 8, 0]
      .map((sh) => ch(sh).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase()
  );
}

/** Rec. 601 luma of a colour, 0-255. */
const luma = (hex: string) => {
  const n = Number.parseInt(hex.replace("#", "").slice(0, 6), 16);
  return 0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255);
};

/** Luma below which a fill takes white text. */
const DARK_LUMA = 150;

/** Whether a fill is dark enough to take white text. */
export const isDark = (hex: string) => hex.replace("#", "").length >= 6 && luma(hex) < DARK_LUMA;

/** Text uses the deck's theme body font, so a chart follows its template. */
export const THEME_FONT = "+mn-lt";

/** A curve is drawn as this many straight segments. */
export const CURVE_SEGMENTS = 16;

/** Fill opacities. */
export const OPACITY = {
  /** A sankey ribbon, so the ribbons it crosses show through. */
  ribbon: 0.42,
  /** The share of an accent mixed with white for a tinted cell, and for a stripe. */
  tint: 0.18,
  stripe: 0.07,
} as const;

/** Stroke weights in points, as Office writes them. */
export const STROKE = {
  axis: 0.75,
  grid: 0.25,
  trend: 1,
  leader: 0.5,
  /** Dashed outlines and date lines. */
  heavy: 1.5,
  /** A data series' line in a line chart. */
  series: 1.75,
} as const;

/** Spacing. */
export const SPACE = {
  /** Outside tick length, in points (Office's default). */
  tick: 4,
  /** Between a tick and its label, between a mark and its label, inside a legend row: em. */
  pad: 0.25,
  /** Between blocks that stack (axis labels and title, legend and plot, legend rows): em. */
  gap: 0.5,
  /** A label set farther than this from its anchor hangs on a leader: em. */
  near: 1,
  /** A leader that may run any way (an area's labels) is at most two line heights long: farther out a label no longer reads as its anchor's. em. */
  reach: 2 * LINE_HEIGHT,
  /** A legend swatch's size: em. */
  swatch: 0.7,
  /** Tick labels stand at least this far apart along their axis: em. */
  tickSpace: 1,
  /** A value-axis break leaves this gap on the axis: em. */
  breakGap: 0.75,
  /** Between neighbouring bars on a band scale, as a share of the band: a gap of 80% of a bar's width. */
  bandGap: 0.8 / 1.8,
  /** A Harvey ball's or checkbox's side in a line of text: em. */
  symbol: 1,
  /** A table's rating arrow: one and a half line heights tall. em. */
  rating: 1.5 * LINE_HEIGHT,
  /** A table's tick: one line height tall. em. */
  tickMark: LINE_HEIGHT,
  /** A timeline bar's thickness and a milestone's height: em. */
  bar: 0.6,
  /** Room round a connector's ends so its arrowhead stays inside its box, in points. */
  connectorEnd: 6,
  /** A bullet's hanging indent: em. */
  bullet: 0.9,
  /** A table sized to fit leaves this much above and below a row's text, so its rows are double-spaced: em. */
  rowAir: LINE_HEIGHT / 2,
  /** A logo placeholder's width over its height: two wide to one tall. */
  logo: 2,
  /** The side guides together leave the plot at least this share of the box. */
  plotShare: 0.5,
} as const;

/** Text keeps this clearance from other text, in em: more across than down, since a line box already carries leading. */
export const CLEARANCE = { x: 0.4, y: 0.1 } as const;

/** A value axis has at most this many tick intervals; with 1-2-2.5-5 steps that gives 4 to 8. */
export const TICK_INTERVALS = 8;

/** Text shrinks in these steps before it is dropped; the floor is the smallest size still read as the chart's text. */
export const SHRINK = [1, 0.85, 0.7] as const;
/** No text is drawn smaller than this, in points. */
export const MIN_FONT = 6;
/** Labels wrap to at most this many lines. */
export const MAX_LABEL_LINES = 2;

/**
 * Label placement costs, in points of distance from the anchor. Hard rules (no overlap, inside the bounds, off
 * foreign marks) are not costs.
 */
export const LABEL_COST = {
  /** Per step down the candidate preference order: em. */
  rank: 0.25,
  /** For a label that needs a leader: em. */
  leader: 1,
  /** Per shape step (wrapped, smaller): em. */
  shape: 0.5,
} as const;

/** Office facts and chart defaults that set geometry. */
export const OFFICE = {
  /** Office's largest bubble spans this share of the plot's shorter side at bubble scale 100. */
  bubbleDiameter: 0.25,
  bubbleScaleMax: 300,
  /** The bubble scale for a new chart. */
  bubbleScale: 87,
  /** A pulled-out pie slice moves out by this share of the radius (c:explosion 10). */
  pieExplosion: 0.1,
  /** A native scatter marker's size in points. */
  markerSize: 7,
  /** The marker size on a line series, in points. */
  lineMarkerSize: 5,
  /** Excel's automatic axis starts at zero unless the data's spread is under this share of its top. */
  zeroShare: 1 / 6,
  /** The master's body text size, which the agenda takes. */
  bodySize: 28,
  /** How far a chevron's point reaches, as a share of its height, so it keeps its angle as it grows. */
  chevronPoint: 0.18,
} as const;

/** Glyphs drawn as strokes, in fractions of their box: a checkbox's tick and cross. */
export const GLYPH = {
  tick: [
    { x: 0.2, y: 0.55 },
    { x: 0.42, y: 0.78 },
    { x: 0.82, y: 0.25 },
  ],
  /** A block arrow pointing right: a shaft half its height and a head half its length. */
  arrow: [
    { x: 0, y: 0.25 },
    { x: 0.5, y: 0.25 },
    { x: 0.5, y: 0 },
    { x: 1, y: 0.5 },
    { x: 0.5, y: 1 },
    { x: 0.5, y: 0.75 },
    { x: 0, y: 0.75 },
  ],
  cross: [
    [{ x: 0.25, y: 0.25 }, { x: 0.75, y: 0.75 }],
    [{ x: 0.75, y: 0.25 }, { x: 0.25, y: 0.75 }],
  ],
} as const;
