import type { Pt, Rect } from "./geom.ts";
import type { LabelSpec } from "./labels.ts";
import type { Guide } from "./layout.ts";
import type { Mark } from "./scene.ts";

export type OverlayContext = {
  plot: Rect;
  frame: Rect;
  fontSize: number;
  /** A series endpoint, stack high or waterfall closing level. Missing values have no anchor. */
  anchor(category: string, series?: string): Pt | undefined;
  /** One slot per guide requested by this overlay. */
  slots: Rect[];
};
export type Overlay = {
  guides?: readonly Guide[];
  layout(context: OverlayContext): { marks?: Mark[]; labels?: LabelSpec[] };
};

/** Give every extra guide its own outer band unless the author explicitly shares a layer. */
export function overlayGuides(overlays: readonly Pick<Overlay, "guides">[], builtins: Guide[]): Guide[] {
  const outer = 1 + Math.max(0, ...builtins.map((g) => g.layer ?? 0));
  const extra = overlays.flatMap((o) => o.guides ?? []).map((g, i) => ({ layer: outer + i, ...g }));
  return [...extra, ...builtins];
}

export function applyOverlays(
  overlays: readonly Overlay[],
  slots: Rect[],
  context: Omit<OverlayContext, "slots">,
  marks: Mark[],
  labels: LabelSpec[],
) {
  let offset = 0;
  for (const overlay of overlays) {
    const end = offset + (overlay.guides?.length ?? 0);
    const result = overlay.layout({ ...context, slots: slots.slice(offset, end) });
    marks.push(...(result.marks ?? []));
    labels.push(...(result.labels ?? []));
    offset = end;
  }
}
