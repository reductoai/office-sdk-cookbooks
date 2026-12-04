// Layout checks over the native engine's layout IR: what PowerPoint would draw, in points.
// A page from runPptxPipelineNode, read loosely without its type.
type LayoutPage = unknown;

export type Box = { left: number; top: number; width: number; height: number };
export type TextInk = {
  text: string;
  box: Box;
  size: number;
  color: string;
  z: number;
  bold: boolean;
  /** Paragraph source, to find words split across lines. */
  src?: { body: number; offset: number; length: number };
};
type Poly = { x: number; y: number }[];
export type FillLayer = { z: number; color: string; polys: Poly[]; bbox: Box; part?: string };
export type Segment = {
  z: number;
  color: string;
  width: number;
  a: { x: number; y: number };
  b: { x: number; y: number };
};
export type Issue = { kind: string; detail: string };

const PT = 2540 / 72;

/** Polygons of an SVG path of M/L/C/Z commands; cubic curves are flattened. */
function polys(d: string, dx: number, dy: number): Poly[] {
  const out: Poly[] = [];
  let cur: Poly = [];
  const tokens = d.match(/[MLCZHVQA]|-?[\d.]+(?:e-?\d+)?/gi) ?? [];
  let cmd = "";
  const nums: number[] = [];
  const at = (i: number) => ({ x: (nums[i]! + dx) / PT, y: (nums[i + 1]! + dy) / PT });
  const flush = () => {
    if (cmd === "C") {
      for (let i = 0; i + 5 < nums.length; i += 6) {
        const p0 = cur[cur.length - 1] ?? at(i);
        const [p1, p2, p3] = [at(i), at(i + 2), at(i + 4)];
        for (let k = 1; k <= 8; k++) {
          const t = k / 8,
            u = 1 - t;
          const [a, b, c, e] = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t];
          cur.push({
            x: a * p0.x + b * p1.x + c * p2.x + e * p3.x,
            y: a * p0.y + b * p1.y + c * p2.y + e * p3.y,
          });
        }
      }
    } else for (let i = 0; i + 1 < nums.length; i += 2) cur.push(at(i));
    nums.length = 0;
  };
  for (const t of tokens) {
    if (/[a-z]/i.test(t)) {
      flush();
      if (t === "M" && cur.length) (out.push(cur), (cur = []));
      if (t === "Z" || t === "z") (cur.length && out.push(cur), (cur = []));
      cmd = t.toUpperCase();
    } else nums.push(Number(t));
  }
  flush();
  if (cur.length) out.push(cur);
  return out;
}

function bboxOf(ps: Poly[]): Box {
  let l = Infinity,
    t = Infinity,
    r = -Infinity,
    b = -Infinity;
  for (const p of ps)
    for (const q of p)
      ((l = Math.min(l, q.x)),
        (t = Math.min(t, q.y)),
        (r = Math.max(r, q.x)),
        (b = Math.max(b, q.y)));
  return { left: l, top: t, width: r - l, height: b - t };
}

function inPolys(ps: Poly[], x: number, y: number): boolean {
  let inside = false;
  for (const p of ps)
    for (let i = 0, j = p.length - 1; i < p.length; j = i++) {
      const a = p[i]!,
        b = p[j]!;
      if (a.y > y !== b.y > y && x < ((b.x - a.x) * (y - a.y)) / (b.y - a.y) + a.x)
        inside = !inside;
    }
  return inside;
}

type Origin = { x: number; y: number };

/** One run's ink: the middle 60% of its line box (Arial caps are 0.72 em of a 1.15 em line), trailing spaces dropped. */
function runInk(run: any, z: number, o: Origin): TextInk {
  const h = run.h / PT;
  const trimmed = run.text.replace(/\s+$/, "");
  const w = (run.w / PT) * (trimmed.length / Math.max(1, run.text.length));
  const src = run.source;
  return {
    text: run.text,
    box: { left: run.x / PT - o.x, top: run.y / PT + h * 0.2 - o.y, width: w, height: h * 0.6 },
    size: run.style.sizePt,
    color: run.style.color,
    bold: !!run.style.bold,
    z,
    src: src && { body: src.bodyIndex, offset: src.textOffset, length: src.textLength },
  };
}

function readRects(page: any, o: Origin, fills: FillLayer[]) {
  for (const r of page.rects ?? []) {
    if (!r.fill) continue;
    const b = r.bbox;
    const corners = [
      [b.x, b.y],
      [b.x + b.w, b.y],
      [b.x + b.w, b.y + b.h],
      [b.x, b.y + b.h],
    ];
    const ps = [corners.map(([x, y]) => ({ x: x! / PT - o.x, y: y! / PT - o.y }))];
    fills.push({ z: r.z ?? -1, color: r.fill, polys: ps, bbox: bboxOf(ps) });
  }
}

function readFills(page: any, o: Origin, fills: FillLayer[], strokes: Segment[]) {
  readRects(page, o, fills);
  for (const a of page.anchors ?? [])
    for (const s of a.image?.shapes ?? []) {
      const ps = polys(s.d ?? "", a.bbox.x + (s.dxHmm ?? 0), a.bbox.y + (s.dyHmm ?? 0)).map((p) =>
        p.map((q) => ({ x: q.x - o.x, y: q.y - o.y })),
      );
      const z = a.z ?? 0;
      if (s.fill && s.fill !== "none")
        fills.push({ z, color: s.fill, polys: ps, bbox: bboxOf(ps), part: s.part });
      if (!s.stroke || s.fill || /grid/i.test(s.part ?? "")) continue;
      for (const p of ps)
        for (let i = 1; i < p.length; i++) {
          // A stroke as thick as a label (a football bar) is a fill that text may sit on.
          if (s.stroke.widthPt >= 6) {
            const band = [thickBand(p[i - 1]!, p[i]!, s.stroke.widthPt / 2)];
            fills.push({ z, color: s.stroke.color, polys: band, bbox: bboxOf(band) });
            continue;
          }
          strokes.push({
            z,
            color: s.stroke.color,
            width: s.stroke.widthPt,
            a: p[i - 1]!,
            b: p[i]!,
          });
        }
    }
}

function thickBand(a: { x: number; y: number }, b: { x: number; y: number }, r: number): Poly {
  const len = Math.hypot(b.x - a.x, b.y - a.y) || 1;
  const nx = (-(b.y - a.y) / len) * r,
    ny = ((b.x - a.x) / len) * r;
  return [
    { x: a.x + nx, y: a.y + ny },
    { x: b.x + nx, y: b.y + ny },
    { x: b.x - nx, y: b.y - ny },
    { x: a.x - nx, y: a.y - ny },
  ];
}

export type PageInk = { texts: TextInk[]; fills: FillLayer[]; strokes: Segment[] };

/** Text ink, fills and strokes of one laid-out page, offset so the frame's top left is 0,0. */
export function readPage(page: LayoutPage, origin: Origin = { x: 0, y: 0 }): PageInk {
  const p = page as any;
  const texts: TextInk[] = [];
  for (const line of p.lines ?? [])
    for (const run of line.runs ?? [])
      if (run.text?.trim()) texts.push(runInk(run, line.z ?? 0, origin));
  const fills: FillLayer[] = [];
  const strokes: Segment[] = [];
  readFills(p, origin, fills, strokes);
  return { texts, fills, strokes };
}

const lum = (hex: string) => {
  const m = /^#?([\da-f]{2})([\da-f]{2})([\da-f]{2})/i.exec(hex);
  if (!m) return 1;
  const c = [m[1], m[2], m[3]].map((h) => {
    const v = parseInt(h!, 16) / 255;
    return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * c[0]! + 0.7152 * c[1]! + 0.0722 * c[2]!;
};
export const contrast = (a: string, b: string) => {
  const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p);
  return (x! + 0.05) / (y! + 0.05);
};

const meet = (a: Box, b: Box, slack: number) => {
  const x = Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left);
  const y = Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top);
  return x > slack && y > slack ? { x, y } : null;
};

function segHitsBox(s: Segment, b: Box): boolean {
  // Liang-Barsky clip of the segment against the box.
  let t0 = 0,
    t1 = 1;
  const dx = s.b.x - s.a.x,
    dy = s.b.y - s.a.y;
  const p = [-dx, dx, -dy, dy];
  const q = [s.a.x - b.left, b.left + b.width - s.a.x, s.a.y - b.top, b.top + b.height - s.a.y];
  for (let i = 0; i < 4; i++) {
    if (p[i] === 0) {
      if (q[i]! < 0) return false;
    } else {
      const t = q[i]! / p[i]!;
      if (p[i]! < 0) t0 = Math.max(t0, t);
      else t1 = Math.min(t1, t);
    }
  }
  return t0 < t1;
}

export type CheckOptions = {
  /** The component's frame; ink outside it by more than 2pt is reported. */
  frame?: Box;
  /** The component's base font size; text drawn below 70% of it is reported as shrunk. */
  fontSize?: number;
};

const quote = (s: string) => JSON.stringify(s.length > 40 ? s.slice(0, 40) + "…" : s);
type Check = (page: PageInk, opts: CheckOptions) => Issue[];

/** Text of two different shapes whose ink meets. */
const textOverlaps: Check = ({ texts }) => {
  const out: Issue[] = [];
  for (let i = 0; i < texts.length; i++)
    for (let j = i + 1; j < texts.length; j++) {
      const a = texts[i]!,
        b = texts[j]!;
      const o = a.z !== b.z && meet(a.box, b.box, 1);
      if (o)
        out.push({
          kind: "text/text",
          detail: `${quote(a.text)} × ${quote(b.text)} (${o.x.toFixed(0)}×${o.y.toFixed(0)})`,
        });
    }
  return out;
};

/** The topmost fill under a point beneath z, or the white slide. */
function backdrop(fills: FillLayer[], x: number, y: number, z: number) {
  let color = "#ffffff",
    bz = -Infinity;
  for (const f of fills) {
    // A shape's own fill lies under its text, so it counts at the text's z.
    if (f.z > z || f.z < bz) continue;
    const b = f.bbox;
    if (x < b.left || x > b.left + b.width || y < b.top || y > b.top + b.height) continue;
    if (inPolys(f.polys, x, y)) ((color = f.color), (bz = f.z));
  }
  return { color, z: bz };
}

const SAMPLES = [
  [0.5, 0.5],
  [0.1, 0.2],
  [0.9, 0.2],
  [0.1, 0.8],
  [0.9, 0.8],
] as const;

/** The worst contrast of a text against what lies under five points of its ink, and the highest backdrop. */
function legibility(t: TextInk, fills: FillLayer[]) {
  let worst = Infinity,
    bg = "",
    z = -Infinity;
  for (const [u, v] of SAMPLES) {
    const under = backdrop(fills, t.box.left + t.box.width * u, t.box.top + t.box.height * v, t.z);
    z = Math.max(z, under.z);
    const c = contrast(t.color, under.color);
    if (c < worst) ((worst = c), (bg = under.color));
  }
  return { worst, bg, z };
}

/** Text off its fill (white on white), text crossed by a line drawn over its backdrop. */
const legible: Check = ({ texts, fills, strokes }) => {
  const out: Issue[] = [];
  for (const t of texts) {
    const { worst, bg, z } = legibility(t, fills);
    if (worst < 1.6)
      out.push({
        kind: "low-contrast",
        detail: `${quote(t.text)} ${t.color} on ${bg} (${worst.toFixed(2)})`,
      });
    const b = t.box;
    const inner = { left: b.left + 1, top: b.top + 1, width: b.width - 2, height: b.height - 2 };
    if (inner.width <= 0 || inner.height <= 0) continue;
    // A stroke under the text's own backdrop (a pill over an arrow) is hidden.
    const s = strokes.find((s) => s.z !== t.z && s.z > z && segHitsBox(s, inner));
    if (!s) continue;
    // Thin pale rules (gridlines, separators) stay legible under text; think-cell draws labels over them.
    const grid = s.width <= 0.75 && contrast(s.color, "#ffffff") < 4.5;
    out.push({
      kind: grid ? "text/gridline" : "text/stroke",
      detail: `${quote(t.text)} crossed by ${s.color}/${s.width} at ${s.a.x.toFixed(0)},${s.a.y.toFixed(0)}→${s.b.x.toFixed(0)},${s.b.y.toFixed(0)}`,
    });
  }
  return out;
};

/** Text under 6pt, or shrunk below 70% of the component's font size. */
const sizes: Check = ({ texts }, { fontSize }) =>
  texts.flatMap((t) =>
    t.size < 5.95
      ? [{ kind: "tiny-text", detail: `${quote(t.text)} at ${t.size.toFixed(1)}pt` }]
      : fontSize && t.size < fontSize * 0.7
        ? [
            {
              kind: "shrunk-text",
              detail: `${quote(t.text)} at ${t.size.toFixed(1)}pt of ${fontSize}`,
            },
          ]
        : [],
  );

/** Ink more than 2pt outside the frame. */
const inFrame: Check = ({ texts }, { frame: f }) =>
  f
    ? texts
        .filter(
          ({ box: b }) =>
            b.left < f.left - 2 ||
            b.top < f.top - 2 ||
            b.left + b.width > f.left + f.width + 2 ||
            b.top + b.height > f.top + f.height + 2,
        )
        .map((t) => ({
          kind: "outside-frame",
          detail: `${quote(t.text)} at ${t.box.left.toFixed(0)},${t.box.top.toFixed(0)} ${t.box.width.toFixed(0)}×${t.box.height.toFixed(0)}`,
        }))
    : [];

/** A word split across two lines: consecutive runs of one paragraph that meet with no space between letters. */
const wordBreaks: Check = ({ texts }) => {
  const out: Issue[] = [];
  const paragraphs = new Map<string, TextInk[]>();
  for (const t of texts) {
    if (!t.src) continue;
    const key = `${t.z}/${t.src.body}`;
    paragraphs.set(key, [...(paragraphs.get(key) ?? []), t]);
  }
  for (const runs of paragraphs.values()) {
    runs.sort((a, b) => a.src!.offset - b.src!.offset);
    for (let i = 1; i < runs.length; i++) {
      const a = runs[i - 1]!,
        b = runs[i]!;
      const joined =
        a.src!.offset + a.src!.length === b.src!.offset && Math.abs(a.box.top - b.box.top) >= 1;
      if (joined && /[\p{L}\p{N}.]$/u.test(a.text) && /^[\p{L}\p{N}.%]/u.test(b.text))
        out.push({ kind: "word-break", detail: `${quote(a.text)} | ${quote(b.text)}` });
    }
  }
  return out;
};

const EDGES = [...SAMPLES, [0.02, 0.02], [0.98, 0.02], [0.02, 0.98], [0.98, 0.98]] as const;

/** A label the layout left out although its spot lies in the frame, on one fill, clear of every text. */
export function droppedWithRoom(
  page: PageInk,
  dropped: { text: string; box: Box; why: string; fill?: string }[],
  frame: Box,
): Issue[] {
  return dropped.flatMap((d) => {
    const b = d.box;
    const inside =
      b.left >= frame.left &&
      b.top >= frame.top &&
      b.left + b.width <= frame.left + frame.width &&
      b.top + b.height <= frame.top + frame.height;
    // A label hidden where text or a line would cross it had no room.
    if (!inside || page.texts.some((t) => meet(t.box, b, 0))) return [];
    if (page.strokes.some((s) => segHitsBox(s, b))) return [];
    const under = new Set(
      EDGES.map(
        ([u, v]) =>
          backdrop(page.fills, b.left + b.width * u, b.top + b.height * v, Infinity).color,
      ),
    );
    if (under.size > 1 || (d.fill && !under.has(d.fill.toLowerCase()))) return [];
    return [
      {
        kind: "dropped-label",
        detail: `${quote(d.text)} (${d.why}) at ${b.left.toFixed(0)},${b.top.toFixed(0)}`,
      },
    ];
  });
}

export const CHECKS: readonly Check[] = [textOverlaps, legible, sizes, inFrame, wordBreaks];

/** Every layout defect of one page: overlapping text, unreadable text, broken words, tiny or shrunk text, ink outside the frame. */
export function checkPage(page: PageInk, opts: CheckOptions = {}): Issue[] {
  return CHECKS.flatMap((check) => check(page, opts));
}
