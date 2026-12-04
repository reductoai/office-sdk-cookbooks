import type { PptxComponent } from "@reductoai/pptx/components";
import { chartFallback, type Datasheet, addLabel, dataDecimals, fmtVal } from "./shared.ts";

export type SankeyLink = { source: string; target: string; value: number };

export type SankeyState = {
  widthPt: number;
  heightPt: number;
  unitPrefix?: string;
  unitSuffix?: string;
  nodeColors?: Record<string, string>;
  /** Colours for nodes without a nodeColors entry, in order of first appearance. */
  colors?: string[];
  links: SankeyLink[];
  datasheet?: Datasheet;
};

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

type LayoutNode = {
  name: string;
  col: number;
  value: number;
  x: number;
  y: number;
  h: number;
  outCursor: number;
  inCursor: number;
};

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

export function computeSankey(state: SankeyState) {
  const W = state.widthPt;
  const H = state.heightPt;
  const padLeft = 112;
  const padRight = 126;
  const padTop = 20;
  const padBottom = 18;
  const nodeW = 14;

  const names: string[] = [];
  const seen = new Set<string>();
  const inSum = new Map<string, number>();
  const outSum = new Map<string, number>();
  const parents = new Map<string, string[]>();

  for (const l of state.links) {
    if (l.value <= 0 || !l.source.trim() || !l.target.trim()) continue;
    for (const n of [l.source, l.target]) {
      if (!seen.has(n)) {
        seen.add(n);
        names.push(n);
      }
    }
    outSum.set(l.source, (outSum.get(l.source) ?? 0) + l.value);
    inSum.set(l.target, (inSum.get(l.target) ?? 0) + l.value);
    const list = parents.get(l.target) ?? [];
    list.push(l.source);
    parents.set(l.target, list);
  }

  const colOf = columnsOf(names, parents);

  const maxCol = Math.max(1, ...colOf.values());
  // A middle column's labels sit above its nodes, so its gaps leave room for one.
  const nodeGap = maxCol >= 2 ? 22 : 14;
  const cols: string[][] = Array.from({ length: maxCol + 1 }, () => []);
  for (const n of names) cols[colOf.get(n)!]!.push(n);

  const plotW = W - padLeft - padRight - nodeW;
  const plotH = H - padTop - padBottom;

  let scale = Infinity;
  for (const col of cols) {
    const sum = col.reduce((s, n) => s + Math.max(inSum.get(n) ?? 0, outSum.get(n) ?? 0), 0);
    const avail = plotH - nodeGap * Math.max(0, col.length - 1);
    if (sum > 0) scale = Math.min(scale, avail / sum);
  }
  if (!Number.isFinite(scale)) scale = 1;

  const nodes = new Map<string, LayoutNode>();
  for (let c = 0; c <= maxCol; c++) {
    const col = cols[c]!;
    const x = padLeft + (maxCol === 0 ? 0 : (c / maxCol) * plotW);
    const totalH =
      col.reduce((s, n) => s + Math.max(inSum.get(n) ?? 0, outSum.get(n) ?? 0) * scale, 0) +
      nodeGap * Math.max(0, col.length - 1);
    let y = padTop + (plotH - totalH) / 2;
    for (const name of col) {
      const value = Math.max(inSum.get(name) ?? 0, outSum.get(name) ?? 0);
      const h = Math.max(4, value * scale);
      nodes.set(name, { name, col: c, value, x, y, h, outCursor: y, inCursor: y });
      y += h + nodeGap;
    }
  }

  return { nodes, nodeW, maxCol, scale, slots: linkSlots(state.links, nodes, scale) };
}

/** Each ribbon's top at its source and target: a node's links stack in the order of the far ends, so ribbons do not cross needlessly. */
function linkSlots(links: SankeyLink[], nodes: Map<string, LayoutNode>, scale: number) {
  const live = links.filter((l) => l.value > 0 && nodes.has(l.source) && nodes.has(l.target));
  const thick = (l: SankeyLink) => Math.max(1.5, l.value * scale);
  const stack = (end: "source" | "target", far: "source" | "target") => {
    const at = new Map<SankeyLink, number>();
    const sorted = [...live].sort((a, b) => nodes.get(a[far])!.y - nodes.get(b[far])!.y);
    for (const l of sorted) {
      const node = nodes.get(l[end])!;
      const cursor = end === "source" ? node.outCursor : node.inCursor;
      at.set(l, cursor);
      if (end === "source") node.outCursor += thick(l);
      else node.inCursor += thick(l);
    }
    return at;
  };
  const out = stack("source", "target");
  const into = stack("target", "source");
  return new Map(live.map((l) => [l, { y0: out.get(l)!, y1: into.get(l)!, thick: thick(l) }]));
}

export const sankeyComponent: PptxComponent<SankeyState> = {
  type: "reducto.sankey",
  fallback: (state) =>
    chartFallback(state, (slide) => {
      const frame = slide.shapes.addGeometricShape("Rectangle", {
        left: 0,
        top: 0,
        width: state.widthPt,
        height: state.heightPt,
      });
      frame.fill.clear();
      frame.lineFormat.visible = false;
      const prefix = state.unitPrefix ?? "";
      const suffix = state.unitSuffix ?? "";
      const decimals = dataDecimals(state.links.map((l) => l.value));
      const palette = { ...(state.colors ? {} : DEFAULT_NODE_COLORS), ...state.nodeColors };
      const fallback = state.colors?.length ? state.colors : FALLBACK_PALETTE;
      const { nodes, nodeW, maxCol, slots } = computeSankey(state);

      let colorIdx = 0;
      const colorOf = (name: string): string => {
        if (!palette[name]) {
          palette[name] = fallback[colorIdx++ % fallback.length]!;
        }
        return palette[name]!;
      };

      for (const link of state.links) {
        const slot = slots.get(link);
        if (!slot) continue;
        const src = nodes.get(link.source)!;
        const dst = nodes.get(link.target)!;
        const x0 = src.x + nodeW;
        const x1 = dst.x;
        const y0Top = slot.y0;
        const y0Bot = y0Top + slot.thick;
        const y1Top = slot.y1;
        const y1Bot = y1Top + slot.thick;

        const mx = (x0 + x1) / 2;
        const fb = slide.shapes.buildFreeform("Corner", x0, y0Top);
        fb.addNodes("Curve", "Corner", mx, y0Top, mx, y1Top, x1, y1Top);
        fb.addNodes("Line", "Corner", x1, y1Bot);
        fb.addNodes("Curve", "Corner", mx, y1Bot, mx, y0Bot, x0, y0Bot);
        fb.closeFigure();

        const ribbon = fb.convertToShape();
        const dstColor = colorOf(dst.name);
        const srcColor = colorOf(src.name);
        const useDst =
          dst.name === "COGS" ||
          dst.name === "R&D" ||
          dst.name === "Sales & Mktg" ||
          dst.name === "G&A" ||
          dst.name === "Gross Profit" ||
          dst.name === "Operating Profit";
        ribbon.fill.setSolidColor(useDst ? dstColor : srcColor);
        ribbon.fill.transparency = 0.58;
        ribbon.lineFormat.visible = false;
      }

      for (const node of nodes.values()) {
        const bar = slide.shapes.addGeometricShape("Rectangle", {
          left: node.x,
          top: node.y,
          width: nodeW,
          height: node.h,
        });
        bar.fill.setSolidColor(colorOf(node.name));
        bar.lineFormat.visible = false;

        const valStr = fmtVal(node.value, prefix, suffix, decimals);
        const label = `${node.name}\r${valStr}`;
        if (node.col === 0) {
          addLabel(
            slide,
            label,
            { left: 0, top: node.y + node.h / 2 - 14, width: node.x - 8, height: 28 },
            { size: 9.5, color: "#0F172A", bold: true, align: "Right" },
          );
        } else if (node.col === maxCol) {
          addLabel(
            slide,
            label,
            {
              left: node.x + nodeW + 8,
              top: node.y + node.h / 2 - 14,
              width: state.widthPt - (node.x + nodeW + 8),
              height: 28,
            },
            { size: 9.5, color: "#0F172A", bold: true, align: "Left" },
          );
        } else {
          addLabel(
            slide,
            `${node.name} · ${valStr}`,
            { left: node.x - 68, top: node.y - 18, width: 150, height: 16 },
            { size: 9.5, color: "#0F172A", bold: true, align: "Center", valign: "Bottom" },
          );
        }
      }
    }),
};
