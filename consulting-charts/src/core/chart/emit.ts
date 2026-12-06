// The only chart file that touches a slide: draws a scene's marks as PowerPoint shapes.
import { addNativeBars, addNativeBubbles, addNativeLines, addNativePie, type Slide } from "./native.ts";
import type { Rect } from "./geom.ts";
import { THEME_FONT } from "./theme.ts";
import type { Pt } from "./geom.ts";
import { type Mark, type MarkerShape, type Scene, type Stroke, translate } from "./scene.ts";

const SHAPE = { circle: "Ellipse", square: "Rectangle", diamond: "Diamond", triangle: "Triangle" } as const;

function addMarker(slide: Slide, at: Pt, shape: MarkerShape, color: string, size: number) {
  const m = slide.shapes.addGeometricShape(SHAPE[shape], { left: at.x - size / 2, top: at.y - size / 2, width: size, height: size });
  m.fill.setSolidColor(color);
  m.lineFormat.visible = false;
}

const ALIGN = { left: "Left", center: "Center", right: "Right" } as const;
const PRESET_DASH = { dash: "dash", longDash: "lgDash" } as const;

function addLine(slide: Slide, a: Pt, b: Pt, stroke: Stroke) {
  const l = slide.shapes.addLine("Straight", {
    left: Math.min(a.x, b.x),
    top: Math.min(a.y, b.y),
    width: Math.abs(b.x - a.x),
    height: Math.abs(b.y - a.y),
  });
  if ((b.x - a.x) * (b.y - a.y) < 0) l.flip("Vertical");
  l.lineFormat.color = stroke.color;
  l.lineFormat.weight = stroke.weight;
  if (stroke.dash) l.lineFormat.presetDash = PRESET_DASH[stroke.dash];
  if (stroke.arrow) {
    const end = (b.x - a.x || b.y - a.y) >= 0;
    Object.assign(l.lineFormat, end
      ? { endArrowheadStyle: "Triangle", endArrowheadLength: "Medium", endArrowheadWidth: "Medium" }
      : { beginArrowheadStyle: "Triangle", beginArrowheadLength: "Medium", beginArrowheadWidth: "Medium" });
  }
  return l;
}

function emitMark(slide: Slide, m: Mark): void {
  let shape: { name: string } | undefined;
  switch (m.kind) {
    case "group":
      for (const c of m.marks) emitMark(slide, c);
      return;
    case "line":
      shape = addLine(slide, m.seg[0], m.seg[1], m.stroke);
      break;
    case "path": {
      if (!m.fill) {
        const stroke = m.stroke;
        if (stroke) m.points.slice(1).forEach((p, i) => addLine(slide, m.points[i]!, p, stroke));
        return;
      }
      const [first, ...rest] = m.points;
      if (!first) return;
      const fb = slide.shapes.buildFreeform("Corner", first.x, first.y);
      for (const p of rest) fb.addNodes("Line", "Corner", p.x, p.y);
      fb.closeFigure();
      const s = fb.convertToShape();
      s.fill.setSolidColor(m.fill);
      if (m.opacity !== undefined) s.fill.transparency = 1 - m.opacity;
      if (m.stroke) {
        s.lineFormat.color = m.stroke.color;
        s.lineFormat.weight = m.stroke.weight;
      } else s.lineFormat.visible = false;
      shape = s;
      break;
    }
    case "rect":
    case "disc": {
      const box =
        m.kind === "rect"
          ? m.rect
          : { left: m.disc.x - m.disc.r, top: m.disc.y - m.disc.r, width: 2 * m.disc.r, height: 2 * m.disc.r };
      const preset = m.kind === "rect" ? (m.preset ?? "Rectangle") : "Ellipse";
      const s = slide.shapes.addGeometricShape(preset as "Rectangle", box);
      if (m.kind === "rect") {
        m.adjustments?.forEach((v, i) => s.adjustments.set(i, v));
        if (m.rotation) s.rotation = m.rotation;
      }
      const fill = s.fill as typeof s.fill & { setPatternFill?: (p: object) => void };
      if (m.kind === "rect" && m.hatch && fill.setPatternFill)
        fill.setPatternFill({ pattern: "LightDownwardDiagonal", foregroundColor: m.hatch, backgroundColor: "#FFFFFF" });
      else if (m.fill) s.fill.setSolidColor(m.fill);
      else s.fill.clear();
      if (m.stroke) {
        s.lineFormat.color = m.stroke.color;
        s.lineFormat.weight = m.stroke.weight;
        if (m.stroke.dash) s.lineFormat.presetDash = PRESET_DASH[m.stroke.dash];
      } else s.lineFormat.visible = false;
      shape = s;
      break;
    }
    case "marker":
      addMarker(slide, m.at, m.shape, m.color, m.size);
      return;
    case "text": {
      const tb = slide.shapes.addTextBox(m.lines.join("\n"), m.box);
      tb.fill.clear();
      tb.lineFormat.visible = false;
      const tf = tb.textFrame;
      tf.leftMargin = tf.rightMargin = tf.topMargin = tf.bottomMargin = 0;
      tf.wordWrap = false;
      tf.verticalAlignment = "Top";
      tf.textRange.paragraphFormat.horizontalAlignment = ALIGN[m.style.align ?? "center"];
      Object.assign(tf.textRange.font, {
        name: THEME_FONT,
        size: m.style.size,
        color: m.style.color,
        bold: m.style.bold ?? false,
      });
      // Inline bold: each bold run's characters, lines one paragraph break apart.
      let at = 0;
      for (const line of m.runs ?? []) {
        for (const r of line) {
          if (r.bold && !m.style.bold) tf.textRange.getSubstring(at, r.text.length).font.bold = true;
          at += r.text.length;
        }
        at += 1;
      }
      if (m.rotation) tb.rotation = m.rotation;
      shape = tb;
      break;
    }
    case "native":
      if (m.chart.type === "bubble") addNativeBubbles(slide, m.plot, m.chart.series, m.chart.axes);
      else if (m.chart.type === "pie") addNativePie(slide, m.plot, m.chart);
      else if (m.chart.type === "lines") addNativeLines(slide, m.plot, m.chart.series, m.chart.options);
      else addNativeBars(slide, m.plot, m.chart.categories, m.chart.series, m.chart.options);
      return;
  }
  if (m.name && shape) shape.name = m.name;
}

/** Draws a scene on a slide, its origin at the slide's `at`. */
export function emit(scene: Scene, slide: Slide, at: Pt = { x: 0, y: 0 }): void {
  for (const m of scene.marks) emitMark(slide, at.x || at.y ? translate(m, at.x, at.y) : m);
}
