import type { PptxComponent } from "@reductoai/pptx/components";
import {
  COLORS,
  CURVE_SEGMENTS,
  OPACITY,
  SPACE,
  type LabelSpec,
  type Mark,
  type Pt,
  type Rect,
  type Scene,
  besides,
  cubic,
  em,
  frameMark,
  labelMarks,
  lineHeight,
  measure,
  place,
  rectAt,
  sizesFor,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import * as z from "zod";
import { chartFallback, Datasheet, dataDecimals, fmtVal, DEFAULT_FONT_SIZE } from "./shared.ts";

export const SankeyLink = z.strictObject({
  source: z.string(),
  target: z.string(),
  value: z.number().positive(),
});
export type SankeyLink = z.infer<typeof SankeyLink>;

export const SankeyState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  nodeColors: z.record(z.string(), z.string()).optional(),
  /** Colours for nodes without a nodeColors entry, in order of first appearance. */
  colors: z.array(z.string()).optional(),
  links: z.array(SankeyLink),
  datasheet: Datasheet.optional(),
});
export type SankeyState = z.infer<typeof SankeyState>;

const DEFAULT_NODE_COLORS: Record<string, string> = {
  Cloud: "#1D4ED8",
  Licenses: "#3B82F6",
  Services: "#60A5FA",
  "Total Revenue": "#0F172A",
  "Gross Profit": "#059669",
  COGS: "#DC2626",
  "Operating Profit": "#047857",
  "R&D": "#EF4444",
  "Sales & Mktg": "#F87171",
  "G&A": "#FCA5A5",
};

const FALLBACK_PALETTE = [
  "#1D4ED8",
  "#2563EB",
  "#0F172A",
  "#059669",
  "#DC2626",
  "#047857",
  "#EF4444",
  "#64748B",
];

export const DEFAULT_SANKEY: SankeyState = {
  widthPt: 864,
  heightPt: 392,
  unitPrefix: "$",
  unitSuffix: "B",
  links: [
    { source: "Cloud", target: "Total Revenue", value: 68 },
    { source: "Licenses", target: "Total Revenue", value: 32 },
    { source: "Services", target: "Total Revenue", value: 20 },
    { source: "Total Revenue", target: "Gross Profit", value: 86 },
    { source: "Total Revenue", target: "COGS", value: 34 },
    { source: "Gross Profit", target: "Operating Profit", value: 28 },
    { source: "Gross Profit", target: "R&D", value: 22 },
    { source: "Gross Profit", target: "Sales & Mktg", value: 26 },
    { source: "Gross Profit", target: "G&A", value: 10 },
  ],
};

type Node = { name: string; col: number; value: number; rect: Rect; sources: number };

/** Each node's column: one past its deepest parent. */
function columnsOf(names: string[], parents: Map<string, string[]>): Map<string, number> {
  const colOf = new Map<string, number>();
  const depth = (name: string, trail = new Set<string>()): number => {
    if (colOf.has(name)) return colOf.get(name)!;
    if (trail.has(name)) return 0;
    trail.add(name);
    const ps = parents.get(name) ?? [];
    const d = ps.length === 0 ? 0 : Math.max(...ps.map((p) => depth(p, trail) + 1));
    colOf.set(name, d);
    return d;
  };
  for (const n of names) depth(n);
  return colOf;
}

const live = (links: SankeyLink[]) => links.filter((l) => l.value > 0 && l.source.trim() && l.target.trim());

/**
 * Nodes in columns by depth, each as tall as its larger side, a column's nodes spread evenly over the plot; the scale
 * is the fullest column's. Ribbons leave and enter a node in the order of their far ends, so they do not cross needlessly.
 */
export function computeSankey(state: SankeyState, plot: Rect = rectAt(0, 0, state.widthPt, state.heightPt), gap = 0) {
  const fs = DEFAULT_FONT_SIZE;
  const nodeW = em(fs, SPACE.swatch);
  const links = live(state.links);
  const names = [...new Set(links.flatMap((l) => [l.source, l.target]))];
  const sum = (end: "source" | "target", n: string) =>
    links.reduce((s, l) => s + (l[end] === n ? l.value : 0), 0);
  const parents = new Map(names.map((n) => [n, links.filter((l) => l.target === n).map((l) => l.source)]));
  const colOf = columnsOf(names, parents);
  const maxCol = Math.max(1, ...colOf.values());
  const columns = Array.from({ length: maxCol + 1 }, (_, c) => names.filter((n) => colOf.get(n) === c));
  const valueOf = (n: string) => Math.max(sum("source", n), sum("target", n));
  let scale = Infinity;
  for (const col of columns) {
    const total = col.reduce((s, n) => s + valueOf(n), 0);
    if (total > 0) scale = Math.min(scale, Math.max(0, plot.height - gap * (col.length - 1)) / total);
  }
  if (!Number.isFinite(scale)) scale = 0;
  const nodes = new Map<string, Node>();
  columns.forEach((col, c) => {
    const x = plot.left + (c / maxCol) * (plot.width - nodeW);
    const used = col.reduce((s, n) => s + valueOf(n) * scale, 0) + gap * (col.length - 1);
    let y = plot.top + (plot.height - used) / 2;
    for (const name of col) {
      const h = valueOf(name) * scale;
      nodes.set(name, { name, col: c, value: valueOf(name), rect: rectAt(x, y, nodeW, h), sources: parents.get(name)!.length });
      y += h + gap;
    }
  });
  const slots = new Map<SankeyLink, { y0: number; y1: number; thick: number }>();
  const cursor = new Map<string, number>();
  const stack = (end: "source" | "target", far: "source" | "target") => {
    const at = new Map<SankeyLink, number>();
    for (const l of [...links].sort((a, b) => nodes.get(a[far])!.rect.top - nodes.get(b[far])!.rect.top)) {
      const k = `${end}:${l[end]}`;
      const y = cursor.get(k) ?? nodes.get(l[end])!.rect.top;
      at.set(l, y);
      cursor.set(k, y + l.value * scale);
    }
    return at;
  };
  const out = stack("source", "target");
  const into = stack("target", "source");
  for (const l of links) slots.set(l, { y0: out.get(l)!, y1: into.get(l)!, thick: l.value * scale });
  return { nodes, nodeW, maxCol, scale, slots };
}

export function sankeyScene(state: SankeyState): Scene {
  const W = state.widthPt;
  const H = state.heightPt;
  const fs = DEFAULT_FONT_SIZE;
  const pad = em(fs, SPACE.pad);
  const decimals = dataDecimals(state.links.map((l) => l.value));
  const fmt = (v: number) => fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", decimals);
  const style = { size: fs, bold: true };

  // Side labels set the margins; middle labels sit in the gaps between nodes and above or below the plot.
  const pre = computeSankey(state);
  const labelOf = (n: Node) => `${n.name}\n${fmt(n.value)}`;
  const widest = (col: number) =>
    Math.max(0, ...[...pre.nodes.values()].filter((n) => n.col === col).map((n) => measure(labelOf(n), style).width));
  const side = (W * (1 - SPACE.plotShare)) / 2;
  const left = Math.min(side, widest(0) + pad);
  const right = Math.min(side, widest(pre.maxCol) + pad);
  const middle = pre.maxCol >= 2;
  const band = middle ? lineHeight(fs) + pad : 0;
  const plot = rectAt(left, band, Math.max(0, W - left - right), Math.max(0, H - 2 * band));
  const { nodes, nodeW, maxCol, slots } = computeSankey(state, plot, Math.max(em(fs, SPACE.gap), band + pad));

  const palette: Record<string, string> = { ...(state.colors ? {} : DEFAULT_NODE_COLORS), ...state.nodeColors };
  const fallback = state.colors?.length ? state.colors : FALLBACK_PALETTE;
  let next = 0;
  const colorOf = (name: string) => (palette[name] ??= fallback[next++ % fallback.length]!);

  const marks: Mark[] = [frameMark(W, H)];
  for (const [link, slot] of slots) {
    const src = nodes.get(link.source)!;
    const dst = nodes.get(link.target)!;
    const x0 = src.rect.left + nodeW;
    const x1 = dst.rect.left;
    const mx = (x0 + x1) / 2;
    const edge = (y0: number, y1: number): Pt[] =>
      cubic({ x: x0, y: y0 }, { x: mx, y: y0 }, { x: mx, y: y1 }, { x: x1, y: y1 }, CURVE_SEGMENTS);
    const top = edge(slot.y0, slot.y1);
    const bottom = edge(slot.y0 + slot.thick, slot.y1 + slot.thick).reverse();
    // A ribbon takes the colour of a target it alone feeds (a breakdown), else its source's (a merge).
    const color = colorOf(dst.sources === 1 ? dst.name : src.name);
    marks.push({ kind: "path", role: "ribbon", key: `${link.source}>${link.target}`, points: [...top, ...bottom], fill: color, opacity: OPACITY.ribbon, obstacle: "hard" });
  }
  for (const n of nodes.values()) marks.push({ kind: "rect", role: "node", key: n.name, rect: n.rect, fill: colorOf(n.name) });

  const order = (n: Node) =>
    n.col === 0 ? (["left", "right", "above", "below"] as const)
    : n.col === maxCol ? (["right", "left", "above", "below"] as const)
    : (["above", "below", "right", "left"] as const);
  const specs: LabelSpec[] = [...nodes.values()].map((n) => {
    const shapes = sizesFor(fs).flatMap((size) => [
      measure(labelOf(n), { ...style, size }),
      measure(`${n.name} ${fmt(n.value)}`, { ...style, size }),
    ]);
    const candidates = besides(n.rect, shapes.map((m, rank) => ({ ...m, rank })), fs, [...order(n)]);
    return { id: n.name, text: labelOf(n), key: n.name, color: COLORS.ink, bold: true, candidates };
  });
  const placed = place(specs, marks, rectAt(0, 0, W, H), fs);
  marks.push(...labelMarks(placed));
  return { width: W, height: H, marks, dropped: placed.dropped };
}

export function renderSankey(slide: Parameters<typeof emit>[1], state: SankeyState): void {
  emit(sankeyScene(state), slide);
}

export const sankeyComponent: PptxComponent<SankeyState> = {
  type: "reducto.sankey",
  fallback: (state) => chartFallback(state, (slide) => renderSankey(slide, state)),
};
