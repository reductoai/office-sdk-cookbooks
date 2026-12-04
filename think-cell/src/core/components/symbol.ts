import type { PptxComponent } from "@reductoai/pptx/components";
import { chartFallback } from "./shared.ts";
import { addCheckbox, addHarveyBall } from "./primitives.ts";

export type SymbolKind = "harvey" | "check";

/** A checkbox: a tick, a cross, or an empty box. */
export type CheckMark = "check" | "cross" | "empty";

/** A standalone Harvey ball or checkbox, as think-cell's "Harvey balls and checkboxes" element. */
export type SymbolState = {
  widthPt: number;
  heightPt: number;
  kind: SymbolKind;
  /** The Harvey ball's filled share, 0 to 1; think-cell steps it in quarters. */
  fill: number;
  mark: CheckMark;
  /** The Harvey ball's fill and outline. */
  color: string;
  /** The symbol's diameter, which think-cell's Font Size sets; the frame never scales it. */
  sizePt?: number;
};

/** think-cell's default diameters: 187,325 EMU for a ball and 188,913 EMU for a checkbox. */
export const SYMBOL_SIZE = { harvey: 14.75, check: 14.875 } as const;

export const DEFAULT_HARVEY_BALL: SymbolState = {
  widthPt: 18,
  heightPt: 18,
  kind: "harvey",
  fill: 0.5,
  mark: "check",
  color: "#000000",
};

export const DEFAULT_CHECKBOX: SymbolState = { ...DEFAULT_HARVEY_BALL, kind: "check" };

const ON: Record<CheckMark, boolean | null> = { check: true, cross: false, empty: null };

export const symbolComponent: PptxComponent<SymbolState> = {
  type: "reducto.symbol",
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
      const cx = state.widthPt / 2;
      const cy = state.heightPt / 2;
      const side = state.sizePt ?? SYMBOL_SIZE[state.kind];
      if (state.kind === "check") {
        addCheckbox(slide, cx, cy, side, ON[state.mark] ?? null, { color: state.color });
        return;
      }
      addHarveyBall(slide, cx, cy, side, state.fill, { fillColor: state.color });
    }),
};
