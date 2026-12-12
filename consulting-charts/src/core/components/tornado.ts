import type { PptxComponent } from "@reductoai/pptx/components";
import {
  type LabelSpec,
  type Mark,
  type Rect,
  type Scene,
  COLORS,
  SPACE,
  band,
  categoryAxis,
  beside,
  bottom,
  centred,
  dock,
  em,
  fit,
  fitReach,
  labelMarks,
  labelShapes,
  legend,
  line,
  measure,
  place,
  rectAt,
  textMark,
  type Guide,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import type { Slide } from "../chart/native.ts";
import * as z from "zod";
import { chartFallback, Datasheet, NamedSeries, fmtVal, fontSizeOf } from "./shared.ts";

export const TornadoRow = z.strictObject({
  label: z.string(),
  /** Left-extending value (for tornado: negative or magnitude of downside; for butterfly: Series A >= 0). */
  left: z.number(),
  /** Right-extending value (for tornado: upside >= 0; for butterfly: Series B >= 0). */
  right: z.number(),
});
export type TornadoRow = z.infer<typeof TornadoRow>;

export const TornadoState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /** Label font size in points; 14 by default. */
  fontSize: z.number().optional(),
  /** `"tornado"` = sensitivity swing around a center spine; `"butterfly"` = opposing comparison with centered labels. */
  mode: z.enum(["tornado", "butterfly"]),
  /** Sort rows descending by total swing (default true for tornado, false for butterfly). */
  sortBySwing: z.boolean().optional(),
  /** Optional base-case label shown at the top of the zero spine (e.g. "Base EBITDA: $42M"). */
  baseLabel: z.string().optional(),
  /** The base case: when set, each row's left and right are outcomes, drawn as swings from it and labelled as values. */
  base: z.number().optional(),
  leftSeries: NamedSeries,
  rightSeries: NamedSeries,
  unitPrefix: z.string().optional(),
  unitSuffix: z.string().optional(),
  decimals: z.number().optional(),
  rows: z.array(TornadoRow),
  /** false: the datasheet runs factors along row 1; by default they run down column A. */
  transposed: z.boolean().optional(),
  datasheet: Datasheet.optional(),
});
export type TornadoState = z.infer<typeof TornadoState>;

export const DEFAULT_TORNADO: TornadoState = {
  widthPt: 864,
  heightPt: 392,
  mode: "tornado",
  sortBySwing: true,
  baseLabel: "Base EBITDA: $42.0M",
  leftSeries: { name: "Downside (-10% driver)", color: "#B91C1C" },
  rightSeries: { name: "Upside (+10% driver)", color: "#1E3A5F" },
  unitPrefix: "$",
  unitSuffix: "M",
  decimals: 1,
  rows: [
    { label: "Enterprise ASP", left: -8.4, right: 9.2 },
    { label: "Net Dollar Retention", left: -6.8, right: 7.5 },
    { label: "Cloud Hosting Cost", left: -4.2, right: 3.9 },
    { label: "Sales Rep Ramp Time", left: -3.5, right: 2.8 },
    { label: "FX (EUR / USD)", left: -2.1, right: 2.3 },
    { label: "Support Headcount", left: -1.6, right: 1.4 },
  ],
};

/**
 * Tornado: bars swing left and right of one spine, row names on the left, each row's swing on the right.
 * Butterfly: two bar sets back to back, row names in the gutter between them.
 */
export function tornadoScene(state: TornadoState): Scene {
  const W = state.widthPt;
  const H = state.heightPt;
  const fs = fontSizeOf(state);
  const frame = rectAt(0, 0, W, H);
  const pad = em(fs, SPACE.pad);
  const style = { size: fs };
  const tornado = state.mode !== "butterfly";
  const fmt = (v: number) => fmtVal(v, state.unitPrefix ?? "", state.unitSuffix ?? "", state.decimals);
  const base = state.base;
  const rows = state.rows.map((r) => {
    const [l, rr] = base === undefined ? [r.left, r.right] : [r.left - base, r.right - base];
    return { label: r.label, l: Math.abs(l), r: Math.abs(rr) };
  });
  if (state.sortBySwing ?? tornado) rows.sort((a, b) => b.l + b.r - (a.l + a.r));
  const endText = (v: number, side: -1 | 1) =>
    !tornado ? fmt(v) : base !== undefined ? fmt(base + side * v) : v === 0 ? fmt(0) : side < 0 ? fmt(-v) : `+${fmt(v)}`;
  const ends = rows.map((r) => ({ l: measure(endText(r.l, -1), style), r: measure(endText(r.r, 1), style) }));
  const baseLabel = tornado ? (state.baseLabel ?? (base === undefined ? undefined : fmt(base))) : undefined;

  const side = (W * (1 - SPACE.plotShare)) / 2;
  const bands = (plot: Rect) => {
    const b = band(rows.length, plot.top, bottom(plot));
    return rows.map((_r, i): [number, number] => [b.start(i), b.start(i) + b.width]);
  };
  const gap = em(fs, SPACE.gap);
  const axisOf = (s: "left" | "right", texts: string[], role: string) =>
    categoryAxis({
      side: s, texts, fontSize: fs, maxWidth: side, role, gap, align: s === "right" ? "far" : "near",
      slots: (p) => {
        const b = band(rows.length, p.top, bottom(p));
        return rows.map((_r, i) => b.slot(i));
      },
    });
  const names = axisOf("left", rows.map((r) => r.label), "row");
  const swing = axisOf("right", rows.map((r) => fmt(r.l + r.r)), "swing");
  const swingHead = measure("Swing", { ...style, bold: true });
  // Butterfly: a gutter for the row names, as wide as the widest name up to both sides' share.
  const gutter = tornado ? 0 : Math.min(2 * side, Math.max(0, ...rows.map((r) => labelShapes(r.label, style)[0]!.width)) + 2 * pad);
  const spines = (plot: Rect) => [plot.left + (plot.width - gutter) / 2, plot.left + (plot.width + gutter) / 2] as const;
  // Header: each series' swatch and name flush against its spine, wrapping in the room beside it.
  const header = (plot: Rect) => {
    const [xl, xr] = spines(plot);
    const room = [xl - pad - frame.left, (tornado ? W - swingHead.width - gap : W) - xr - pad];
    const legends = [state.leftSeries, state.rightSeries].map((s, i) => legend([{ text: s.name, color: s.color, swatch: "square" }], fs, room[i]!));
    return { legends, height: Math.max(...legends.map((l) => l.height), tornado ? swingHead.height : 0) };
  };
  const baseM = baseLabel ? fit(baseLabel, { ...style, bold: true }, W) : null;
  const guides: Guide[] = [{ side: "top", size: (plot) => header(plot).height + pad + (baseM ? baseM.height + pad : 0) }];
  if (tornado) guides.push(names.guide, swing.guide);
  const { plot } = dock(frame, guides, pad);

  const cx = plot.left + plot.width / 2;
  const [xl, xr] = spines(plot);
  const half = xl - plot.left;
  const k = Math.min(
    fitReach(rows.map((r, i) => ({ a: r.l, b: ends[i]!.l.width + pad })), half),
    fitReach(rows.map((r, i) => ({ a: r.r, b: ends[i]!.r.width + pad })), half),
  );
  const marks: Mark[] = [];
  const specs: LabelSpec[] = [];
  const ys = bands(plot);
  rows.forEach((r, i) => {
    const [y0, y1] = ys[i]!;
    const bars = [
      { key: `row:${i}:l`, rect: rectAt(xl - r.l * k, y0, r.l * k, y1 - y0), fill: state.leftSeries.color, text: endText(r.l, -1), out: "left" as const },
      { key: `row:${i}:r`, rect: rectAt(xr, y0, r.r * k, y1 - y0), fill: state.rightSeries.color, text: endText(r.r, 1), out: "right" as const },
    ];
    for (const b of bars) {
      marks.push({ kind: "rect", role: "bar", key: b.key, rect: b.rect, fill: b.fill });
      const candidates = labelShapes(b.text, style).map((m) => beside(b.rect, m, b.out, fs, em(fs, m.rank)));
      specs.push({ id: `value:${b.key}`, text: b.text, key: b.key, role: "value", color: COLORS.ink, candidates });
    }
    if (!tornado) {
      const c = { x: cx, y: (y0 + y1) / 2 };
      const candidates = labelShapes(r.label, style).filter((m) => m.width + 2 * pad <= gutter).map((m) => centred(c, m, em(fs, m.rank)));
      const home = centred(c, labelShapes(r.label, style)[0]!).box;
      specs.push({ id: `row:${String(i).padStart(4, "0")}`, text: r.label, role: "row", color: COLORS.ink, candidates, home });
    }
  });
  if (tornado) specs.push(...names.specs(plot), ...swing.specs(plot));
  for (const x of new Set([xl, xr])) marks.push(line({ x, y: plot.top }, { x, y: bottom(plot) }, "spine"));

  const { legends, height } = header(plot);
  const headTop = plot.top - pad - height;
  const [ll, rl] = legends as [ReturnType<typeof legend>, ReturnType<typeof legend>];
  marks.push(...ll.marks({ x: xl - pad - ll.width, y: headTop }), ...rl.marks({ x: xr + pad, y: headTop }));
  if (tornado) marks.push(textMark(swingHead, { x: W, y: headTop }, 1, 0, { color: COLORS.ink, bold: true, align: "right" }, "swing-head"));
  if (baseM) {
    const x = Math.max(baseM.width / 2, Math.min(W - baseM.width / 2, cx));
    marks.push(textMark(baseM, { x, y: headTop - pad }, 0.5, 1, { color: COLORS.ink, bold: true }, "base"));
  }

  const placement = place(specs, marks, frame, fs);
  marks.push(...labelMarks(placement));
  return { width: W, height: H, marks, dropped: placement.dropped };
}

export function renderTornado(slide: Slide, state: TornadoState): void {
  emit(tornadoScene(state), slide);
}

export const tornadoComponent: PptxComponent<TornadoState> = {
  type: "reducto.tornado",
  fallback: (state) => chartFallback(state, (slide) => renderTornado(slide, state)),
};
