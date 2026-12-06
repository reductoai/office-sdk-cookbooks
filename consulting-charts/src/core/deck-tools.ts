/** Presentation tools, headless: save slides, style files, fields, glyphs, agenda sync and a chart library. */
import type { PowerPointPresentation, Shape } from "@reductoai/pptx/officejs";
import type { NumberStyle } from "./components/index.ts";
import type { AgendaState } from "./components/index.ts";
import {
  insertChart,
  readCharts,
  updateChart,
  type InsertChartOptions,
  type PlacedChart,
} from "./insert.ts";
import type { ChartSpec } from "./spec.ts";

/** Save Slides: the slides at \`indices\` (0-based) as a new .pptx. */
export async function saveSlides(
  deck: PowerPointPresentation,
  indices: number[],
): Promise<Uint8Array> {
  const slides = indices.map((i) => {
    const s = deck.slides.items[i];
    if (!s) throw new Error(`Slide ${i} does not exist`);
    return s;
  });
  const b64 = await deck.slides.exportAsBase64Presentation(slides);
  const out = await (deck.constructor as typeof PowerPointPresentation).fromBytes(
    Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)),
  );
  // Keep only the layouts the saved slides use.
  const used = new Set(out.slides.items.map((s) => s.layout.id));
  for (const m of out.slideMasters.items)
    for (const l of [...m.layouts.items]) if (!used.has(l.id)) l.delete();
  return out.toBytes();
}

/** What a style file sets that charts use: its named color schemes. */
export type ChartStyle = { palettes: Record<string, string[]> };

const hex = (v: string) => "#" + v.replace(/^#/, "").toUpperCase();

/** Reads a style file's color schemes; each fill is \`<color rgb>\` or DrawingML \`<a:srgbClr val>\`. */
export function parseStyleFile(xml: string): ChartStyle {
  const palettes: Record<string, string[]> = {};
  for (const m of xml.matchAll(
    /<(?:\w+:)?colorScheme\b[^>]*\bname="([^"]*)"[^>]*>([\s\S]*?)<\/(?:\w+:)?colorScheme>/g,
  )) {
    const colors = [
      ...m[2]!.matchAll(
        /<(?:\w+:)?(?:color\b[^>]*\brgb|srgbClr\b[^>]*\bval)="#?([0-9A-Fa-f]{6})"/g,
      ),
    ];
    palettes[m[1]!] = colors.map((c) => hex(c[1]!));
  }
  return { palettes };
}

/** Colors series, slices or groups in order from a style file's scheme (Fill Scheme). */
export function applyScheme<T extends { color?: string }>(items: T[], scheme: string[]): T[] {
  return items.map((it, i) => ({ ...it, color: scheme[i % scheme.length]! }));
}

/** File name, path and slide number fields: \`{fileName}\`, \`{path}\` and \`{slideNumber}\` in any text. */
export function applyFields(
  deck: PowerPointPresentation,
  fields: { fileName?: string; path?: string; date?: string },
): number {
  let n = 0;
  const hosts = [
    ...deck.slideMasters.items
      .flatMap((m) => [m, ...m.layouts.items])
      .map((h) => ({ shapes: h.shapes, i: -1 })),
    ...deck.slides.items.map((s, i) => ({ shapes: s.shapes, i })),
  ];
  hosts.forEach(({ shapes, i }) => {
    const all: Record<string, string | undefined> = {
      ...fields,
      ...(i >= 0 ? { slideNumber: String(i + 1) } : {}),
    };
    for (const shape of shapes.items) {
      const range = shape.textFrame?.textRange;
      const text = range?.text;
      if (!range || !text || !text.includes("{")) continue;
      const next = text.replace(/\{(\w+)\}/g, (whole, k: string) => all[k] ?? whole);
      if (next !== text) {
        range.text = next;
        n++;
      }
    }
  });
  return n;
}

/** Glyphs for Insert Symbol. */
export const GLYPHS = {
  check: "✓",
  cross: "✗",
  arrowUp: "↑",
  arrowDown: "↓",
  arrowRight: "→",
  arrowUpRight: "↗",
  arrowDownRight: "↘",
  harvey0: "○",
  harvey1: "◔",
  harvey2: "◑",
  harvey3: "◕",
  harvey4: "●",
  star: "★",
  dot: "•",
  delta: "Δ",
  approx: "≈",
} as const;

/** Appends a glyph to a shape's text. */
export function insertGlyph(shape: Shape, glyph: keyof typeof GLYPHS): void {
  shape.textFrame.textRange.text = shape.textFrame.textRange.text + GLYPHS[glyph];
}

/** Gives every agenda copy with \`agendaId\` a new chapter list; a copy whose chapter was renamed follows it by index. */
export async function updateAgenda(
  deck: PowerPointPresentation,
  agendaId: string,
  chapters: AgendaState["chapters"],
): Promise<number> {
  const copies = readCharts(deck).filter(
    (c) => c.kind === "agenda" && c.state.agendaId === agendaId,
  );
  for (const c of copies) {
    const prev = c.state as AgendaState;
    const at = prev.chapters.findIndex((ch) => ch.title === prev.current);
    const current =
      prev.current == null
        ? null
        : ((chapters.find((ch) => ch.title === prev.current) ?? chapters[at])?.title ?? null);
    await updateChart(deck, c.id, { chapters, current });
  }
  return copies.length;
}

type LibraryEntry = { spec: ChartSpec; tags: string[] };
const COLOR_KEYS = new Set([
  "color",
  "totalColor",
  "accentColor",
  "summaryColor",
  "milestoneColor",
  "highlightColor",
  "fillColor",
]);

/** Clears colours so the destination palette paints them (Use Destination Formatting). */
function stripColors(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(stripColors);
  if (!v || typeof v !== "object") return v;
  return Object.fromEntries(
    Object.entries(v).flatMap(([k, x]) =>
      COLOR_KEYS.has(k) ? (k === "color" ? [[k, ""]] : []) : [[k, stripColors(x)]],
    ),
  );
}

/** A chart library: named chart specs to search and insert with their own or the destination's formatting. */
export class ChartLibrary {
  readonly #items = new Map<string, LibraryEntry>();

  save(name: string, spec: ChartSpec, opts: { tags?: string[] } = {}): void {
    this.#items.set(name, { spec: structuredClone(spec), tags: opts.tags ?? [] });
  }

  remove(name: string): void {
    this.#items.delete(name);
  }

  /** Names whose name, tags or kind contain \`query\`. */
  search(query = ""): string[] {
    const q = query.toLowerCase();
    return [...this.#items]
      .filter(([n, e]) => [n, e.spec.kind, ...e.tags].some((s) => s.toLowerCase().includes(q)))
      .map(([n]) => n);
  }

  get(name: string): ChartSpec | undefined {
    return this.#items.get(name)?.spec;
  }

  async insert(
    deck: PowerPointPresentation,
    name: string,
    opts: InsertChartOptions & { formatting?: "source" | "destination" } = {},
  ): Promise<PlacedChart> {
    const entry = this.#items.get(name);
    if (!entry)
      throw new Error(`No library item "${name}"; have ${[...this.#items.keys()].join(", ")}`);
    const { formatting = "source", ...rest } = opts;
    const spec =
      formatting === "destination" ? (stripColors(entry.spec) as ChartSpec) : entry.spec;
    return insertChart(deck, spec, rest);
  }

  toJSON(): Record<string, LibraryEntry> {
    return Object.fromEntries(this.#items);
  }

  static fromJSON(json: Record<string, LibraryEntry>): ChartLibrary {
    const lib = new ChartLibrary();
    for (const [n, e] of Object.entries(json)) lib.save(n, e.spec, { tags: e.tags });
    return lib;
  }
}

/** The locale of every chart in the presentation (a BCP 47 tag such as "en-GB"): each redraws its dates in it. */
export async function setLocale(deck: PowerPointPresentation, locale: string): Promise<number> {
  const charts = readCharts(deck);
  for (const c of charts) await updateChart(deck, c.id, { locale });
  return charts.length;
}

/**
 * How every chart in the presentation prints numbers: its `locale` (decimal mark and grouping, and its dates too)
 * and whether thousands are grouped (`grouping`). Each chart redraws; a field left out keeps the chart's own.
 */
export async function setNumberFormat(deck: PowerPointPresentation, style: NumberStyle): Promise<number> {
  const charts = readCharts(deck);
  const patch = Object.fromEntries(Object.entries(style).filter(([, v]) => v !== undefined));
  for (const c of charts) await updateChart(deck, c.id, patch);
  return charts.length;
}
