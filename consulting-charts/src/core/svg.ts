import { sectors } from "./chart/sectors.ts";
import type { Mark, Scene, Stroke } from "./chart/scene.ts";
import type { Pt, Rect } from "./chart/geom.ts";
import type { NativePie } from "./chart/native.ts";
import { lineHeight } from "./chart/text.ts";

const escapeXml = (s: string) =>
  s
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
// Never pass through paint servers, CSS expressions or external references from chart input.
const paint = (s?: string) =>
  !s
    ? "none"
    : /^#?[0-9a-f]{3}(?:[0-9a-f]{3})?$/i.test(s)
      ? "#" + s.replace(/^#/, "")
      : /^[a-z]+$/i.test(s)
        ? s
        : "none";
const xy = ({ x, y }: Pt) => `${x},${y}`;
const stroke = (s?: Stroke) =>
  !s
    ? ""
    : ` stroke="${paint(s.color)}" stroke-width="${s.weight}"` +
      (s.dash ? ` stroke-dasharray="${s.dash === "longDash" ? "8 4" : "4 3"}"` : "");
const rotate = (r: Rect, angle?: number) =>
  !angle ? "" : ` transform="rotate(${angle} ${r.left + r.width / 2} ${r.top + r.height / 2})"`;

function wedge(c: Pt, r: number, inner: number, start: number, end: number) {
  const at = (a: number, radius: number) => xy({ x: c.x + Math.sin(a) * radius, y: c.y - Math.cos(a) * radius });
  // Split full circles into two arcs. The inside of a ring winds in reverse.
  const arc = (radius: number, a: number, b: number, sweep: number) =>
    [(a + b) / 2, b].map((t) => `A${radius} ${radius} 0 0 ${sweep} ${at(t, radius)}`).join("");
  const back = inner ? at(end, inner) + arc(inner, end, start, 0) : xy(c);
  return `d="M${at(start, r)}${arc(r, start, end, 1)}L${back}Z"`;
}

function pie(p: NativePie, box: Rect) {
  const pull = (p.pulled?.percent ?? 0) / 100;
  const r = box.width / (2 * (1 + pull));
  return sectors(p.slices, p.firstAngle)
    .map(({ data, startAngle, endAngle }, i) => {
      if (data.value <= 0) return "";
      const mid = (startAngle + endAngle) / 2;
      const d = i === p.pulled?.index ? r * pull : 0;
      const c = { x: box.left + box.width / 2 + d * Math.sin(mid), y: box.top + box.height / 2 - d * Math.cos(mid) };
      return `<path fill="${paint(data.color)}" ${wedge(c, r, (r * p.hole) / 100, startAngle, endAngle)}/>`;
    })
    .join("");
}

function rectangle(m: Extract<Mark, { kind: "rect" }>) {
  const { left: x, top: y, width: w, height: h } = m.rect;
  const cx = x + w / 2,
    cy = y + h / 2;
  const style = `fill="${paint(m.fill)}"${stroke(m.stroke)}${rotate(m.rect, m.rotation)}`;
  const tip = Math.min(w / 2, h / 2);
  switch (m.preset) {
    case "Ellipse":
      return `<ellipse cx="${cx}" cy="${cy}" rx="${w / 2}" ry="${h / 2}" ${style}/>`;
    case "Pie": {
      const [a = 270, b = 0] = m.adjustments ?? [];
      const start = ((a + 90) * Math.PI) / 180;
      return `<g ${style}><path ${wedge({ x: cx, y: cy }, w / 2, 0, start, start + (((b - a + 360) % 360) * Math.PI) / 180)}/></g>`;
    }
    case "Triangle":
      return `<path d="M${cx} ${y}L${x + w} ${y + h}H${x}Z" ${style}/>`;
    case "LeftArrow":
      return `<path d="M${x} ${cy}L${x + w} ${y}V${y + h}Z" ${style}/>`;
    case "RightBracket":
    case "RightBrace":
      return `<path d="M${x} ${y}h${w}v${h}h${-w}" ${style}/>`;
    case "RightArrow":
    case "Chevron":
    case "HomePlate":
      return `<path d="M${x} ${y}H${x + w - tip}L${x + w} ${cy}L${x + w - tip} ${y + h}H${x}L${x + (m.preset === "Chevron" ? tip : 0)} ${cy}Z" ${style}/>`;
    default:
      return `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${m.preset === "RoundRectangle" ? tip : 0}" ${style}/>`;
  }
}

function draw(m: Mark): string {
  switch (m.kind) {
    case "group":
      return m.marks.map(draw).join("");
    case "native":
      return m.chart.type === "pie" ? pie(m.chart, m.plot) : m.drawn.map(draw).join("");
    case "rect":
      return rectangle(m);
    case "disc":
      return `<circle cx="${m.disc.x}" cy="${m.disc.y}" r="${m.disc.r}" fill="${paint(m.fill)}"${stroke(m.stroke)}/>`;
    case "line": {
      const [a, b] = m.seg;
      const path = `<path d="M${xy(a)}L${xy(b)}"${stroke(m.stroke)}/>`;
      if (!m.stroke.arrow) return path;
      const angle = (Math.atan2(b.y - a.y, b.x - a.x) * 180) / Math.PI;
      return (
        path +
        `<path transform="translate(${xy(b)}) rotate(${angle}) scale(${m.stroke.weight})" d="M0 0L-5 2V-2Z" fill="${paint(m.stroke.color)}"/>`
      );
    }
    case "path": {
      const tag = m.fill ? "polygon" : "polyline";
      return `<${tag} points="${m.points.map(xy).join(" ")}" fill="${paint(m.fill)}" fill-opacity="${m.opacity ?? 1}"${stroke(m.stroke)}/>`;
    }
    case "marker": {
      const r = m.size / 2;
      const shape = {
        circle: `<circle r="${r}"/>`,
        square: `<rect x="${-r}" y="${-r}" width="${m.size}" height="${m.size}"/>`,
        triangle: `<path d="M0 ${-r}L${r} ${r}H${-r}Z"/>`,
        diamond: `<path d="M0 ${-r}L${r} 0L0 ${r}L${-r} 0Z"/>`,
      }[m.shape];
      return `<g transform="translate(${xy(m.at)})" fill="${paint(m.color)}">${shape}</g>`;
    }
    case "text": {
      const { box, style } = m;
      const [anchor, fraction]: [string, number] =
        style.align === "left" ? ["start", 0] : style.align === "right" ? ["end", 1] : ["middle", 0.5];
      const lines = m.lines.map((s, i) => {
        const content =
          m.runs?.[i]
            ?.map((r) => (r.bold ? `<tspan font-weight="bold">${escapeXml(r.text)}</tspan>` : escapeXml(r.text)))
            .join("") ?? escapeXml(s);
        return `<tspan x="${box.left + box.width * fraction}" y="${box.top + (i + 0.5) * lineHeight(style.size)}">${content}</tspan>`;
      });
      return `<text text-anchor="${anchor}" dominant-baseline="central" font-size="${style.size}" font-weight="${style.bold ? "bold" : "normal"}" fill="${paint(style.color)}"${rotate(box, m.rotation)}>${lines.join("")}</text>`;
    }
  }
}

/** Standalone vector preview. Native Office shapes are approximated using scene geometry. */
export function renderSvg(scene: Scene): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${scene.width} ${scene.height}" width="${scene.width}" height="${scene.height}" font-family="Aptos, Arial, sans-serif" xml:space="preserve">${scene.marks.map(draw).join("")}</svg>`;
}
