// A chart's output: typed marks in drawing order. Charts build scenes; only emit.ts turns them into slide shapes.
import type {
  BubbleSeries,
  NativeBarOptions,
  NativeLineOptions,
  NativeLineSeries,
  NativePie,
  NativeSeries,
} from "./native.ts";
import { type Disc, type Pt, type Rect, type Segment, type Shape, cutSegment } from "./geom.ts";
import type { Run, TextStyle } from "./text.ts";

/** `arrow` puts an arrowhead at the segment's end. */
export type Stroke = { color: string; weight: number; dash?: "dash" | "longDash"; arrow?: boolean };
export type MarkerShape = "circle" | "square" | "diamond" | "triangle";

/**
 * How label placement treats a mark: `hard` is never covered by a foreign label, `soft` costs a label that crosses it,
 * `none` is ignored (gridlines). Defaults: lines and paths soft, everything else hard.
 */
export type Obstacle = "hard" | "soft" | "none";

type Base = {
  /** What the mark is (`axis`, `tick`, `grid`, `label`, `bubble`...): tests and the editor find marks by it. */
  role: string;
  /** Which datum it shows, e.g. a point's or series' name. A label may cover marks with its own key. */
  key?: string;
  obstacle?: Obstacle;
  /** A reference line (value line, date line): it breaks where a label crosses it. */
  breaks?: boolean;
  /** The emitted shape's name. */
  name?: string;
};

/** A native chart PowerPoint draws itself, pinned to `plot`; the overlays use the same scales. */
export type NativeChart =
  | {
      type: "bubble";
      series: BubbleSeries[];
      axes: { xMin: number; xMax: number; yMin: number; yMax: number; bubbleScale?: number };
    }
  | { type: "bars"; categories: string[]; series: NativeSeries[]; options: NativeBarOptions }
  | ({ type: "pie" } & NativePie)
  | { type: "lines"; series: NativeLineSeries[]; options: NativeLineOptions };

export type Mark = Base &
  (
    | {
        kind: "rect";
        rect: Rect;
        fill?: string;
        stroke?: Stroke;
        /** A PowerPoint preset drawn in the rect instead of a rectangle (an arrow, a bracket). */
        preset?: string;
        adjustments?: number[];
        /** Degrees clockwise about the rect's centre; placement treats the mark as its rotated bounding box. */
        rotation?: number;
        /** Light diagonal hatch lines in this colour on white (a residual "Other" segment); `fill` where it cannot be drawn. */
        hatch?: string;
      }
    | { kind: "disc"; disc: Disc; fill: string; stroke?: Stroke }
    | { kind: "line"; seg: Segment; stroke: Stroke }
    | {
        kind: "path";
        points: Pt[];
        stroke?: Stroke;
        /** A filled path is a closed polygon (a sankey ribbon); `opacity` is its fill's. */
        fill?: string;
        opacity?: number;
      }
    | {
        kind: "text";
        box: Rect;
        lines: string[];
        /** Each line's runs, when some words are bold and some not. */
        runs?: Run[][];
        style: TextStyle & { color: string };
        /** Degrees clockwise about the box's centre; `box` is the unrotated box, placement uses its rotated bounds. */
        rotation?: number;
        /** The key of the one foreign mark the text lies wholly on (a line's value inside a column). */
        on?: string;
      }
    | { kind: "marker"; at: Pt; shape: MarkerShape; size: number; color: string }
    | {
        kind: "native";
        plot: Rect;
        chart: NativeChart;
        /** What PowerPoint will draw (bubbles, markers, bars): placed against and checked, not emitted. */
        drawn: Mark[];
      }
    | { kind: "group"; name: string; marks: Mark[] }
  );

export type TextMark = Extract<Mark, { kind: "text" }>;

/** A label the chart left out, where it would have gone, and why. */
export type Dropped = { text: string; box: Rect; reason: string };

export type Scene = { width: number; height: number; marks: Mark[]; dropped: Dropped[] };

/** An invisible rect over the whole scene, so the emitted group spans the frame even where nothing is drawn. */
export const frameMark = (width: number, height: number): Mark => ({
  kind: "rect",
  role: "frame",
  rect: { left: 0, top: 0, width, height },
  obstacle: "none",
});

/** Every mark, with groups and native charts opened up. */
export function flatten(marks: Mark[]): Mark[] {
  return marks.flatMap((m) =>
    m.kind === "group" ? flatten(m.marks) : m.kind === "native" ? [m, ...flatten(m.drawn)] : [m],
  );
}

export const obstacleOf = (m: Mark): Obstacle =>
  m.obstacle ?? (m.kind === "line" || m.kind === "path" ? "soft" : "hard");

/** The geometry of a mark, as shapes. */
export function shapesOf(m: Mark): Shape[] {
  switch (m.kind) {
    case "rect":
    case "text": {
      const r = m.kind === "rect" ? m.rect : m.box;
      const a = ((m.rotation ?? 0) * Math.PI) / 180;
      const [c, s] = [Math.abs(Math.cos(a)), Math.abs(Math.sin(a))];
      const [w, h] = [r.width * c + r.height * s, r.width * s + r.height * c];
      return [{ kind: "rect", rect: { left: r.left + (r.width - w) / 2, top: r.top + (r.height - h) / 2, width: w, height: h } }];
    }
    case "disc":
      return [{ kind: "disc", disc: m.disc }];
    case "marker":
      return [{ kind: "disc", disc: { ...m.at, r: m.size / 2 } }];
    case "line":
      return [{ kind: "segment", seg: m.seg }];
    case "path":
      if (m.fill) return [{ kind: "polygon", points: m.points }];
      return m.points.slice(1).map((p, i) => ({ kind: "segment", seg: [m.points[i]!, p] }));
    default:
      return [];
  }
}

/** A mark moved by (dx, dy). */
export function translate(m: Mark, dx: number, dy: number): Mark {
  const p = (q: Pt): Pt => ({ x: q.x + dx, y: q.y + dy });
  const r = (q: Rect): Rect => ({ ...q, left: q.left + dx, top: q.top + dy });
  switch (m.kind) {
    case "rect":
      return { ...m, rect: r(m.rect) };
    case "text":
      return { ...m, box: r(m.box) };
    case "disc":
      return { ...m, disc: { ...m.disc, ...p(m.disc) } };
    case "marker":
      return { ...m, at: p(m.at) };
    case "line":
      return { ...m, seg: [p(m.seg[0]), p(m.seg[1])] };
    case "path":
      return { ...m, points: m.points.map(p) };
    case "native":
      return { ...m, plot: r(m.plot), drawn: m.drawn.map((d) => translate(d, dx, dy)) };
    case "group":
      return { ...m, marks: m.marks.map((d) => translate(d, dx, dy)) };
  }
}

export const texts = (scene: Scene) =>
  flatten(scene.marks).filter((m): m is TextMark => m.kind === "text");

/** A line mark cut where it would cross `rects`. An arrowhead marks the line's end, so only the piece that keeps that end keeps it. */
export function cutLine(m: Mark & { kind: "line" }, rects: Rect[]): Mark[] {
  const end = m.seg[1];
  return cutSegment(m.seg, rects).map((seg) => {
    const keepsEnd = seg[1].x === end.x && seg[1].y === end.y;
    return { ...m, seg, stroke: m.stroke.arrow && !keepsEnd ? { ...m.stroke, arrow: false } : m.stroke };
  });
}
