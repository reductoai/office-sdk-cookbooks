import type { ComponentContext } from "@reductoai/pptx-editor";

/** Subtle think-cell-style selection pill mounted over the native fallback in the editor. */
export function mountSelectionBadge(label: string) {
  return (el: HTMLElement, ctx: ComponentContext<unknown>) => {
    if (ctx.presenting || ctx.readOnly) return;
    const badge = document.createElement("div");
    badge.className = "tc-stage-badge";
    badge.textContent = label;
    el.append(badge);
    return () => badge.remove();
  };
}

type Sized = { widthPt: number; heightPt: number };

// One state for every element: the editor mounts an element again during a drag and after each commit.
const pointer = { down: false, upAt: -1, committedAt: -1, installed: false };

/** Follows drags of a resize handle only, so a click elsewhere that changes an element's size commits nothing. */
function trackPointer() {
  if (pointer.installed || typeof window === "undefined") return;
  pointer.installed = true;
  window.addEventListener(
    "pointerdown",
    (e) => {
      const target = e.target instanceof Element ? e.target : null;
      pointer.down = Boolean(target?.closest(".obj-handle:not(.is-rotate)"));
    },
    true,
  );
  window.addEventListener(
    "pointerup",
    () => {
      if (pointer.down) pointer.upAt = performance.now();
      pointer.down = false;
    },
    true,
  );
}

/**
 * The selection badge, plus a redraw at the new size once a handle drag ends, so shapes are laid
 * out again instead of stretched. `natural` is the height the fallback draws when it fits its content.
 */

export function mountResizable<S extends Sized>(label: string, natural?: (state: S) => number) {
  const badge = mountSelectionBadge(label);
  return (el: HTMLElement, ctx: ComponentContext<S>) => {
    const unbadge = badge(el, ctx as ComponentContext<unknown>);
    if (ctx.presenting || ctx.readOnly) return unbadge;
    trackPointer();
    let timer: ReturnType<typeof setTimeout> | undefined;
    let dragged = false;
    const settle = () => {
      clearTimeout(timer);
      timer = setTimeout(() => {
        if (pointer.down) return settle();
        if (!dragged || ctx.rotDeg !== 0 || pointer.committedAt === pointer.upAt) return;
        dragged = false;
        const { w: width, h: height } = ctx.box;
        const want = natural?.(ctx.state) ?? ctx.state.heightPt;
        if (Math.abs(width - ctx.state.widthPt) < 0.5 && Math.abs(height - want) < 0.5) return;
        pointer.committedAt = pointer.upAt;
        void ctx.commit({ ...ctx.state, widthPt: width, heightPt: height });
      }, 250);
    };
    // Only a size change during or just after a pointer drag is the user's, and one drag commits once:
    // the redraw remounts the element, and its first observation must not feed back.
    const resized = () => {
      if (!pointer.down && performance.now() - pointer.upAt > 400) return;
      dragged = true;
      settle();
    };
    const ro = new ResizeObserver(resized);
    ro.observe(el);
    return () => {
      clearTimeout(timer);
      ro.disconnect();
      unbadge?.();
    };
  };
}
