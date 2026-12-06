/**
 * Smart shapes and shape tools, headless: process arrows, text boxes, alignment, sizing, grouping,
 * images and icons. Each is a plain PowerPoint shape, so an agent can edit it directly.
 */
import type { Shape, Slide } from "@reductoai/pptx/officejs";
import { OFFICE, THEME_FONT } from "./chart/theme.ts";
import { lineHeight, lineWidth, measure } from "./chart/text.ts";

import type { Rect as Box } from "./chart/geom.ts";

export type SmartShapeKind = "chevron" | "pentagon" | "roundedRect" | "rectangle" | "textBox";

export type SmartShapeSpec = Box & {
  kind: SmartShapeKind;
  text?: string;
  /** Fill colour (white by default); a text box has none unless given. */
  fill?: string;
  /** Outline colour, or null for none (0.75pt black by default; a text box has none). */
  outline?: string | null;
  textColor?: string;
  fontSize?: number;
  bold?: boolean;
  align?: "Left" | "Center" | "Right";
  /** Locked edges: a later `sameSize` or `fitText` leaves them in place. */
  locked?: ("left" | "top" | "right" | "bottom")[];
};

const GEOMETRY = {
  chevron: "Chevron",
  pentagon: "HomePlate",
  roundedRect: "RoundRectangle",
  rectangle: "Rectangle",
} as const;

/** The smart-shape look: white fill, a 0.75pt black outline and 14pt black text at 90% line spacing. */
const LOOK = { fill: "#FFFFFF", ink: "#000000", outline: 0.75, size: 14, lineSpacing: 0.9 };
/** A rounded rectangle's corner radius: one em of its text, capped at half its short side. */
const CORNER_RADIUS = LOOK.size;

const kindOf = (s: Shape) => s.name.replace(/^cc-/, "") as SmartShapeKind;

/** Re-derives the tip depth or corner radius once a smart shape's size changes. */
function refreshGeometry(shape: Shape): void {
  const kind = kindOf(shape);
  const short = Math.max(1, Math.min(shape.width, shape.height));
  if (kind === "chevron" || kind === "pentagon")
    shape.adjustments.set(0, Math.min(1, (OFFICE.chevronPoint * shape.height) / short));
  else if (kind === "roundedRect") shape.adjustments.set(0, Math.min(0.5, CORNER_RADIUS / short));
}

/** Text insets in em: a tip shape keeps more room off its slanted edges; a text box has none. */
const INSET = { tip: 0.4, box: 0.1 };
function insetsOf(kind: SmartShapeKind, size: number) {
  const em = kind === "chevron" || kind === "pentagon" ? INSET.tip : kind === "textBox" ? 0 : INSET.box;
  return { x: em * size, y: em * size };
}

/** Where PowerPoint's preset puts its text frame: a chevron loses both tips, a pentagon half its tip, a corner 29%. */
function geometryInset(shape: Shape): { x: number; y: number } {
  const kind = kindOf(shape);
  const tip = OFFICE.chevronPoint * shape.height;
  if (kind === "chevron") return { x: 2 * tip, y: 0 };
  if (kind === "pentagon") return { x: tip / 2, y: 0 };
  if (kind !== "roundedRect") return { x: 0, y: 0 };
  const corner =
    2 * (1 - Math.SQRT1_2) * Math.min(CORNER_RADIUS, Math.min(shape.width, shape.height) / 2);
  return { x: corner, y: corner };
}

/** Width the text frame leaves for text. */
const textRoom = (shape: Shape, size: number) =>
  Math.max(1, shape.width - geometryInset(shape).x - insetsOf(kindOf(shape), size).x);

/** Inserts a smart shape: a chevron, pentagon (home plate), rounded rectangle, rectangle or text box. */
export function addSmartShape(slide: Slide, spec: SmartShapeSpec): Shape {
  const box = { left: spec.left, top: spec.top, width: spec.width, height: spec.height };
  const boxed = spec.kind !== "textBox";
  const shape = boxed
    ? slide.shapes.addGeometricShape(GEOMETRY[spec.kind as keyof typeof GEOMETRY], box)
    : slide.shapes.addTextBox(spec.text ?? "", box);
  if (boxed) shape.textFrame.textRange.text = spec.text ?? "";
  shape.name = "cc-" + spec.kind;
  const fill = spec.fill ?? (boxed ? LOOK.fill : undefined);
  if (fill) shape.fill.setSolidColor(fill);
  else shape.fill.clear();
  const outline = spec.outline === undefined ? (boxed ? LOOK.ink : null) : spec.outline;
  shape.lineFormat.visible = !!outline;
  if (outline) {
    shape.lineFormat.color = outline;
    shape.lineFormat.weight = LOOK.outline;
  }
  if (boxed) refreshGeometry(shape);
  const size = spec.fontSize ?? LOOK.size;
  const pad = insetsOf(spec.kind, size);
  const tf = shape.textFrame;
  Object.assign(tf, { leftMargin: pad.x, rightMargin: 0, topMargin: pad.y, bottomMargin: pad.y });
  tf.wordWrap = true;
  tf.verticalAlignment = "Middle";
  tf.textRange.paragraphFormat.horizontalAlignment = spec.align ?? "Center";
  tf.textRange.paragraphFormat.lineSpacing = LOOK.lineSpacing;
  Object.assign(tf.textRange.font, {
    name: THEME_FONT,
    size,
    bold: spec.bold ?? false,
    color: spec.textColor ?? LOOK.ink,
  });
  if (spec.locked?.length) shape.tags.add("CHART_LOCK", spec.locked.join(","));
  return shape;
}

/** A process: one chevron (or a leading pentagon then chevrons) per step, side by side, each overlapping the last. */
export function addProcessArrows(
  slide: Slide,
  steps: string[],
  box: Box,
  opts: { first?: "pentagon" | "chevron"; fill?: string; gap?: number } = {},
): Shape[] {
  const n = Math.max(1, steps.length);
  const gap = opts.gap ?? 4;
  const w = (box.width - gap * (n - 1)) / n;
  return steps.map((text, i) =>
    addSmartShape(slide, {
      kind: i === 0 && opts.first === "pentagon" ? "pentagon" : "chevron",
      text,
      fill: opts.fill,
      left: box.left + i * (w + gap),
      top: box.top,
      width: w,
      height: box.height,
    }),
  );
}

const lockedEdges = (s: Shape) =>
  new Set((s.tags.items.find((t) => t.key === "CHART_LOCK")?.value ?? "").split(","));

export type AlignEdge = "left" | "center" | "right" | "top" | "middle" | "bottom";

/** Aligns shapes on the first one's edge. */
export function alignShapes(shapes: Shape[], edge: AlignEdge, to: Shape = shapes[0]!): void {
  for (const s of shapes) {
    if (s === to) continue;
    if (edge === "left") s.left = to.left;
    if (edge === "right") s.left = to.left + to.width - s.width;
    if (edge === "center") s.left = to.left + (to.width - s.width) / 2;
    if (edge === "top") s.top = to.top;
    if (edge === "bottom") s.top = to.top + to.height - s.height;
    if (edge === "middle") s.top = to.top + (to.height - s.height) / 2;
  }
}

/** Spreads shapes so the gaps between them are equal, keeping the outermost two in place. */
export function distributeShapes(shapes: Shape[], axis: "horizontal" | "vertical"): void {
  const h = axis === "horizontal";
  const pos = (s: Shape) => (h ? s.left : s.top);
  const len = (s: Shape) => (h ? s.width : s.height);
  const sorted = [...shapes].sort((a, b) => pos(a) - pos(b));
  if (sorted.length < 3) return;
  const first = sorted[0]!;
  const last = sorted[sorted.length - 1]!;
  const total = sorted.reduce((a, s) => a + len(s), 0);
  const gap = (pos(last) + len(last) - pos(first) - total) / (sorted.length - 1);
  let at = pos(first) + len(first) + gap;
  for (const s of sorted.slice(1, -1)) {
    if (h) s.left = at;
    else s.top = at;
    at += len(s) + gap;
  }
}

/** Gives shapes the same width, height or both: the largest. */
export function sameSize(shapes: Shape[], dim: "width" | "height" | "both"): void {
  const w = Math.max(...shapes.map((s) => s.width));
  const hgt = Math.max(...shapes.map((s) => s.height));
  for (const s of shapes) {
    const locked = lockedEdges(s);
    if (dim !== "height" && !(locked.has("left") && locked.has("right"))) {
      if (locked.has("right")) s.left -= w - s.width;
      s.width = w;
    }
    if (dim !== "width" && !(locked.has("top") && locked.has("bottom"))) {
      if (locked.has("bottom")) s.top -= hgt - s.height;
      s.height = hgt;
    }
  }
}

/** Swaps two shapes' places (Swap), each keeping its size, anchored at the other's top-left. */
export function swapShapes(a: Shape, b: Shape): void {
  const [al, at] = [a.left, a.top];
  a.left = b.left;
  a.top = b.top;
  b.left = al;
  b.top = at;
}

/** Groups shapes into one (Group); returns the group shape. */
export function groupShapes(slide: Slide, shapes: Shape[]): Shape {
  return slide.shapes.addGroup(shapes);
}

/** Dissolves a group back into its members. */
export function ungroupShape(group: Shape): void {
  group.group.ungroup();
}

/** Turns a shape to an angle in degrees, clockwise. */
export function rotateShape(shape: Shape, degrees: number): void {
  shape.rotation = ((degrees % 360) + 360) % 360;
}

/** Mirrors a shape. */
export function flipShape(shape: Shape, axis: "horizontal" | "vertical"): void {
  shape.flip(axis === "horizontal" ? "Horizontal" : "Vertical");
}

/** Brings a shape to the front or sends it to the back. */
export function orderShape(shape: Shape, to: "front" | "back" | "forward" | "backward"): void {
  const map = {
    front: "BringToFront",
    back: "SendToBack",
    forward: "BringForward",
    backward: "SendBackward",
  } as const;
  shape.setZOrder(map[to]);
}

/** Lines `text` wraps to in width `w`; Infinity when a word does not fit. */
function lineCount(text: string, size: number, w: number): number {
  const m = measure(text, { size }, w);
  return m.width > w ? Infinity : m.lines.length;
}

/** The largest size, up to `max`, at which a shape's text fits its box. */
export function fittingFontSize(shape: Shape, max = 14, min = 6): number {
  const text = shape.textFrame.textRange.text;
  for (let size = max; size > min; size -= 0.5) {
    const room = shape.height - 2 * insetsOf(kindOf(shape), size).y - geometryInset(shape).y;
    if (lineCount(text, size, textRoom(shape, size)) * lineHeight(size) * LOOK.lineSpacing <= room)
      return size;
  }
  return min;
}

/** Shared font size: every shape gets the largest size at which all their texts still fit. */
export function sameFontSize(shapes: Shape[], max = 14): number {
  const size = Math.min(...shapes.map((s) => fittingFontSize(s, max)));
  for (const s of shapes) s.textFrame.textRange.font.size = size;
  return size;
}

/** Pixel size of a PNG, JPEG or GIF; null when unknown. */
export function imageSize(bytes: Uint8Array): { width: number; height: number } | null {
  const u32 = (i: number) =>
    ((bytes[i]! << 24) | (bytes[i + 1]! << 16) | (bytes[i + 2]! << 8) | bytes[i + 3]!) >>> 0;
  if (bytes[0] === 0x89 && bytes[1] === 0x50) return { width: u32(16), height: u32(20) };
  if (bytes[0] === 0x47 && bytes[1] === 0x49)
    return { width: bytes[6]! | (bytes[7]! << 8), height: bytes[8]! | (bytes[9]! << 8) };
  if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    for (let i = 2; i + 9 < bytes.length;) {
      if (bytes[i] !== 0xff) return null;
      const marker = bytes[i + 1]!;
      const len = (bytes[i + 2]! << 8) | bytes[i + 3]!;
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker))
        return {
          height: (bytes[i + 5]! << 8) | bytes[i + 6]!,
          width: (bytes[i + 7]! << 8) | bytes[i + 8]!,
        };
      i += 2 + len;
    }
  }
  return null;
}

export type ImageOptions = Box & {
  /** fill: crop to cover the box; fit: the whole image, the frame shrunk to its aspect; stretch: distort to the box. */
  mode?: "fill" | "fit" | "stretch";
  /** Where a fitted image sits in the box. */
  align?: "start" | "center" | "end";
};

/** Image placeholder: puts a picture in a box, cropped to fill it or fitted inside it. */
export function addImage(slide: Slide, bytes: Uint8Array, opts: ImageOptions): Shape {
  const box = { left: opts.left, top: opts.top, width: opts.width, height: opts.height };
  const mode = opts.mode ?? "fill";
  const size = imageSize(bytes);
  if (mode === "fit" && size) {
    const k = Math.min(box.width / size.width, box.height / size.height);
    const w = size.width * k;
    const h = size.height * k;
    const f = opts.align === "start" ? 0 : opts.align === "end" ? 1 : 0.5;
    return slide.shapes.addPicture(bytes, {
      left: box.left + (box.width - w) * f,
      top: box.top + (box.height - h) * f,
      width: w,
      height: h,
    });
  }
  const pic = slide.shapes.addPicture(bytes, box);
  if (mode === "fill" && size) pic.pictureFormat.cropToFill();
  return pic;
}

/** Recolours an SVG icon: every fill and stroke but "none" takes `color`. */
export function recolorSvg(svg: string, color: string): string {
  const painted = svg
    .replace(/(fill|stroke)="(?!none)[^"]*"/g, `$1="${color}"`)
    .replace(/(fill|stroke):\s*(?!none)[^;"]+/g, `$1:${color}`);
  // Paths with no fill of their own inherit the root's.
  return /<svg[^>]*\sfill=/.test(painted)
    ? painted
    : painted.replace(/<svg\b/, `<svg fill="${color}"`);
}

/** Inserts an SVG icon, recoloured, as a picture. */
export function addIcon(slide: Slide, svg: string, opts: Box & { color?: string }): Shape {
  const text = opts.color ? recolorSvg(svg, opts.color) : svg;
  const pic = slide.shapes.addPicture(new TextEncoder().encode(text), {
    left: opts.left,
    top: opts.top,
    width: opts.width,
    height: opts.height,
  });
  pic.name = "cc-icon";
  return pic;
}

/**
 * Automatic sizing: the shape grows to fit its text on its unlocked edges only. Width grows first when
 * top and bottom are both locked; otherwise the height grows about its middle, down from a locked top or up from a
 * locked bottom. A tip or corner keeps its look at the new size.
 */
export function fitToText(shape: Shape): void {
  const locked = lockedEdges(shape);
  const text = shape.textFrame.textRange.text;
  const size = shape.textFrame.textRange.font.size ?? LOOK.size;
  const pad = insetsOf(kindOf(shape), size);
  if (locked.has("top") && locked.has("bottom")) {
    if (locked.has("left") && locked.has("right")) return;
    const need = Math.max(...text.split(/\r|\n/).map((l) => lineWidth(l, { size })));
    const width = shape.width + need - textRoom(shape, size);
    if (width <= shape.width) return;
    if (locked.has("right")) shape.left -= width - shape.width;
    shape.width = width;
    refreshGeometry(shape);
    return;
  }
  const lines = lineCount(text, size, textRoom(shape, size));
  if (!Number.isFinite(lines)) return;
  const height = lines * lineHeight(size) * LOOK.lineSpacing + 2 * pad.y + geometryInset(shape).y;
  const grow = height - shape.height;
  if (locked.has("bottom") && !locked.has("top")) shape.top -= grow;
  else if (!locked.has("top")) shape.top -= grow / 2;
  shape.height = height;
  refreshGeometry(shape);
}
