import type { PptxComponent } from "@reductoai/pptx/components";
import {
  COLORS,
  EPS,
  MAX_LABEL_LINES,
  MAX_ROUNDS,
  MIN_FONT,
  SLACK,
  SPACE,
  STROKE,
  type BoxedText,
  type Dropped,
  type Mark,
  type Rect,
  type Scene,
  type TextStyle,
  balanced,
  boxText,
  boxTexts,
  em,
  frameMark,
  largestSize,
  line,
  lineHeight,
  lineWidth,
  longestWord,
  measure,
  offsets,
  rectAt,
} from "../chart/index.ts";
import { emit } from "../chart/emit.ts";
import type { Slide } from "../chart/native.ts";
import * as z from "zod";
import { chartFallback, Datasheet, fontSizeOf } from "./shared.ts";
import { filledLabel } from "./chain.ts";

/** A group of players on the wall: its label and its logos, by company name. */
export const LogoGroup = z.strictObject({
  label: z.string(),
  logos: z.array(z.string()),
});
export type LogoGroup = z.infer<typeof LogoGroup>;

export const LogoWallState = z.strictObject({
  widthPt: z.number(),
  heightPt: z.number(),
  /** One group with an empty label is a plain wall. */
  groups: z.array(LogoGroup),
  /** Groups side by side under header bars, or stacked with their labels in blocks at the left. */
  layout: z.enum(["columns", "rows"]),
  /** Logos per row in every group; by default each group takes the count that gives the largest placeholders. */
  perRow: z.number().optional(),
  /** Logos drawn with an accent border and bold names. */
  highlight: z.array(z.string()),
  /** The highlight border. */
  accentColor: z.string(),
  /** Label font size in points (14 by default); names take at most this size. */
  fontSize: z.number().optional(),
  datasheet: Datasheet.optional(),
});
export type LogoWallState = z.infer<typeof LogoWallState>;

export const DEFAULT_LOGO_WALL: LogoWallState = {
  widthPt: 864,
  heightPt: 392,
  layout: "columns",
  accentColor: "#A61C1C",
  highlight: ["Kestrel Group"],
  groups: [
    { label: "Platforms", logos: ["Corvane Systems", "Bluefen", "Altamira Cloud", "Quillbridge", "Novaterra", "Peregrine Labs"] },
    { label: "Integrators", logos: ["Hollis & Brandt", "Tidewater Partners", "Kestrel Group", "Marlowe Digital", "Osprey Consulting"] },
    { label: "Specialists", logos: ["Fenwick Analytics", "Larchmont", "Vireo Data", "Ashgrove"] },
    {
      label: "New entrants",
      logos: ["Lumora", "Brightkeel", "Sablewood", "Tessellate AI", "Driftline", "Orinoco Pay", "Halcyon Ledger", "Ferro & Finch"],
    },
  ],
};

/** The largest x in [lo, hi] at which `ok` holds, for `ok` true below some point and false above it; null when none. */
function largest(lo: number, hi: number, ok: (x: number) => boolean): number | null {
  if (ok(hi)) return hi;
  if (!ok(lo)) return null;
  while (hi - lo > EPS * Math.max(1, hi)) {
    const mid = (lo + hi) / 2;
    if (ok(mid)) lo = mid;
    else hi = mid;
  }
  return lo;
}

/** Text for a name at size `size`; bold when highlighted. */
const nameStyle = (size: number, bold: boolean): TextStyle => ({ size, bold, align: "center" });

/** The box a name sits in, a pad inside its placeholder. */
const nameBox = (r: Rect, size: number) => {
  const pad = em(size, SPACE.pad);
  return rectAt(r.left + pad, r.top + pad, Math.max(0, r.width - 2 * pad), Math.max(0, r.height - 2 * pad));
};

const fitsAt = (name: string, bold: boolean, w: number, h: number, size: number) => {
  const box = nameBox(rectAt(0, 0, w, h), size);
  const m = measure(name, nameStyle(size, bold), box.width);
  return m.width <= box.width + SLACK && m.height <= box.height + SLACK;
};

/**
 * The one font size for names in `w` x `h` placeholders: the largest from `want` down at which every name fits its
 * box, wrapped at word breaks; a name that does not fit even at the smallest size is left out of the choice (it drops).
 */
export function logoFontSize(names: { name: string; bold: boolean }[], w: number, h: number, want: number): number {
  const shown = names.filter((n) => fitsAt(n.name, n.bold, w, h, MIN_FONT));
  return largestSize(want, (s) => shown.every((n) => fitsAt(n.name, n.bold, w, h, s))) ?? MIN_FONT;
}

/** A logo placeholder: a white box with a grey hairline border (an accent border, heavy, when highlighted) named after the logo, its name centred. */
export function logoMarks(name: string, rect: Rect, size: number, highlight: string | null, key: string): { mark: Mark; text: BoxedText } {
  const stroke = highlight ? { color: highlight, weight: STROKE.heavy } : { color: COLORS.hairline, weight: STROKE.grid };
  return {
    mark: { kind: "rect", role: "logo", key, rect, fill: COLORS.paper, stroke, name },
    text: { text: name, style: { ...nameStyle(size, !!highlight), color: COLORS.ink }, box: nameBox(rect, size), ax: 0.5, ay: 0.5, role: "logo-name", key },
  };
}

/** A logo placeholder in a line of text (a table's logos cell): room for a name on two lines, at the logo aspect. */
export function logoSize(fs: number) {
  const h = MAX_LABEL_LINES * lineHeight(fs) + 2 * em(fs, SPACE.pad);
  return { w: SPACE.logo * h, h };
}

const span = (k: number, s: number, gap: number) => (k > 0 ? k * s + (k - 1) * gap : 0);
const rowsOf = (n: number, k: number) => (k > 0 ? Math.ceil(n / k) : 0);

/**
 * The wall at label size `fs`: one placeholder size for every group. Each group takes the logos per row (`perRow`,
 * else the count) that gives the largest placeholder at the logo aspect; the placeholder then grows in the direction
 * left free to fill the frame, by at most double its aspect either way.
 */
export function logoWallLayout(state: LogoWallState, fs: number) {
  const W = state.widthPt;
  const H = state.heightPt;
  const pad = em(fs, SPACE.pad);
  const gap = em(fs, SPACE.gap);
  const head: TextStyle = { size: fs, bold: true };
  const groups = state.groups;
  const counts = groups.map((g) => g.logos.length);
  const per = state.perRow ? Math.max(1, Math.round(state.perRow)) : null;
  const labelled = groups.some((g) => g.label.trim());
  const rowsLayout = state.layout === "rows";
  const A = SPACE.logo;
  const between = Math.max(0, groups.length - 1) * gap;

  // columns: header bars over the groups; rows: a label column of blocks, groups a gap apart with a rule between.
  const labelMin = groups.map((g) => (g.label.trim() ? longestWord(g.label, head) + 2 * pad : 0));
  const labelW = rowsLayout && labelled ? Math.max(...groups.map((g) => (g.label.trim() ? (balanced(g.label, head, 2)?.width ?? lineWidth(g.label, head)) + 2 * pad : 0))) : 0;
  const gridLeft = labelW ? labelW + gap : 0;
  const apart = rowsLayout && (labelled || groups.length > 1) ? gap : 0;
  const labelH = (i: number, width: number) => (groups[i]!.label.trim() ? Math.max(lineHeight(fs), measure(groups[i]!.label, head, Math.max(0, width - 2 * pad)).height) + 2 * pad : 0);

  let headerH = rowsLayout || !labelled ? 0 : lineHeight(fs) + 2 * pad;
  const gridTop = () => (headerH ? headerH + gap : 0);
  // Logos per row at placeholder width w and height h; null when a group cannot fit.
  const perRowAt = (w: number, h: number): number[] | null => {
    const ks: number[] = [];
    for (const n of counts) {
      let k: number | null;
      if (per) k = Math.min(per, n);
      else if (rowsLayout) {
        // As many as fit across, then spread evenly over the rows that takes (10 in rows of 8 become 5 and 5).
        const most = Math.min(n, Math.floor((W - gridLeft + gap) / (w + gap) + SLACK));
        k = most > 0 ? Math.ceil(n / rowsOf(n, most)) : 0;
      }
      else {
        k = null;
        for (let j = 1; j <= n && k === null; j++) if (span(rowsOf(n, j), h, gap) <= H - gridTop() + SLACK) k = j;
      }
      if (k === null || (n > 0 && k < 1)) return null;
      ks.push(k);
    }
    return ks;
  };
  const widths = (ks: number[], w: number) => ks.map((k, i) => Math.max(span(k, w, gap), labelMin[i]!));
  const bands = (ks: number[], w: number, h: number) =>
    ks.map((k, i) => Math.max(span(rowsOf(counts[i]!, k), h, gap), labelH(i, labelW)) + apart);
  const fitsWith = (ks: number[], w: number, h: number) =>
    rowsLayout
      ? ks.every((k) => span(k, w, gap) <= W - gridLeft + SLACK) && bands(ks, w, h).reduce((a, b) => a + b, 0) <= H + SLACK
      : widths(ks, w).reduce((a, b) => a + b, 0) + between <= W + SLACK && ks.every((k, i) => span(rowsOf(counts[i]!, k), h, gap) <= H - gridTop() + SLACK);
  const ok = (w: number) => {
    const ks = perRowAt(w, w / A);
    return !!ks && fitsWith(ks, w, w / A);
  };

  let w = 0;
  let ks: number[] = [];
  for (let round = 0; round < MAX_ROUNDS; round++) {
    w = largest(0, W, ok) ?? 0;
    ks = perRowAt(w, w / A) ?? counts.map(() => 0);
    if (rowsLayout || !labelled) break;
    const need = Math.max(0, ...widths(ks, w).map((width, i) => labelH(i, width)));
    if (need <= headerH + EPS) break;
    headerH = need;
  }
  const fits = w > EPS && fitsWith(ks, w, w / A);
  // Grow into the room left free, the counts kept.
  const base = w;
  let h = w / A;
  if (fits) {
    const wide = largest(w, W, (x) => fitsWith(ks, x, h)) ?? w;
    const tall = largest(h, H, (y) => fitsWith(ks, w, y)) ?? h;
    w = Math.min(wide, tall * A * 2);
    h = Math.min(tall, (w / A) * 2);
  }
  const ws = rowsLayout ? groups.map(() => W - gridLeft) : widths(ks, w);
  const xs = rowsLayout ? groups.map(() => gridLeft) : offsets(ws, 0, gap);
  const bs = rowsLayout ? bands(ks, w, h) : groups.map(() => H - gridTop());
  const tops = rowsLayout ? offsets(bs, 0) : groups.map(() => gridTop());
  return { fs, pad, gap, base, w, h, ks, xs, ws, tops, bs, headerH, labelW, gridLeft, apart, fits };
}

/** Each logo's placeholder: in rows from the top left of its group, a gap apart. */
export function logoRects(state: LogoWallState, g: ReturnType<typeof logoWallLayout>) {
  return state.groups.flatMap((grp, i) =>
    grp.logos.map((name, j) => {
      const k = g.ks[i]!;
      const x = g.xs[i]! + (j % k) * (g.w + g.gap);
      const y = g.tops[i]! + g.apart / 2 + Math.floor(j / k) * (g.h + g.gap);
      return { name, group: i, rect: rectAt(x, y, g.w, g.h) };
    }),
  );
}

/** A logo wall as a scene: every logo a placeholder of one size, named after the logo, under or beside its group's label. */
export function logoWallScene(state: LogoWallState): Scene {
  const W = state.widthPt;
  const H = state.heightPt;
  const highlight = new Set(state.highlight);
  const names = state.groups.flatMap((grp) => grp.logos.map((name) => ({ name, bold: highlight.has(name) })));
  // Group labels take the names' size once the names shrink below the label size: smaller labels leave the
  // placeholders more room, so this settles in a few rounds.
  let g = logoWallLayout(state, largestSize(fontSizeOf(state), (s) => logoWallLayout(state, s).fits) ?? MIN_FONT);
  let size = logoFontSize(names, g.w, g.h, g.fs);
  for (let round = 0; round < MAX_ROUNDS && size < g.fs - EPS; round++) {
    const next = logoWallLayout(state, size);
    if (!next.fits) break;
    g = next;
    size = logoFontSize(names, g.w, g.h, g.fs);
  }
  const marks: Mark[] = [frameMark(W, H)];
  const texts: BoxedText[] = [];
  const dropped: Dropped[] = [];
  if (!g.fits) return { width: W, height: H, marks, dropped: state.groups.map((grp) => ({ text: grp.label, box: rectAt(0, 0, W, H), reason: "no room for the group in the frame" })) };
  state.groups.forEach((grp, i) => {
    const key = `group:${i}`;
    const label = { size: g.fs };
    if (state.layout === "rows") {
      const rect = rectAt(0, g.tops[i]! + g.apart / 2, g.labelW, g.bs[i]! - g.apart);
      if (grp.label.trim()) {
        const b = filledLabel(rect, grp.label, label, COLORS.muted, g.pad, "group", key);
        marks.push(b.mark);
        texts.push(b.text);
      }
      const y = g.tops[i]! + g.bs[i]!;
      if (i < state.groups.length - 1) marks.push(line({ x: g.gridLeft, y }, { x: W, y }, "rule", { color: COLORS.hairline, weight: STROKE.grid }));
    } else if (grp.label.trim()) {
      const b = filledLabel(rectAt(g.xs[i]!, 0, g.ws[i]!, g.headerH), grp.label, label, COLORS.muted, g.pad, "group", key);
      marks.push(b.mark);
      texts.push(b.text);
    }
  });
  const logos = logoRects(state, g);
  for (const l of logos) {
    const p = logoMarks(l.name, l.rect, size, highlight.has(l.name) ? state.accentColor : null, `logo:${l.group}:${l.name}`);
    marks.push(p.mark);
    const r = boxText(p.text.text, p.text.style, p.text.box, 0.5, 0.5, "logo-name", p.text.key);
    if ("mark" in r) marks.push({ ...r.mark, name: `${l.name} name` });
    else dropped.push({ ...r.dropped, reason: "does not fit its logo box at the smallest size" });
  }
  const set = boxTexts(texts);
  return { width: W, height: H, marks: [...marks, ...set.marks], dropped: [...dropped, ...set.dropped] };
}

export function renderLogoWall(slide: Slide, state: LogoWallState): void {
  emit(logoWallScene(state), slide);
}

export const logoWallComponent: PptxComponent<LogoWallState> = {
  type: "reducto.logo-wall",
  fallback: (state) => chartFallback(state, (slide) => renderLogoWall(slide, state)),
};
