/**
 * Agent presence cursor over edited regions; geometry is in page ratios, so zoom and relayout keep it aligned.
 */
import type { EditRegion } from "./edit-regions.ts";

const MAX_STOPS = 5;
const DWELL_MS = 650;
const MIN_GLIDE_MS = 340;
const MAX_GLIDE_MS = 900;
const GLIDE_MS_PER_PX = 0.45;
const IDLE_FADE_MS = 3500;
const TURN_END_FADE_MS = 1200;
/** Marks linger a beat after the tour ends, then retire together. */
const WASH_HOLD_MS = 900;
const WASH_OUT_MS = 420;
/** Comfortable viewport band; a stop outside it triggers a follow scroll. */
const BAND_TOP = 0.14;
const BAND_BOTTOM = 0.72;
const SCROLL_ANCHOR = 0.32;
/** The cursor tip sits a little inside the region, like a hand pointing at a line. */
const TIP_INSET_PX = 14;
const TIP_MAX_DESCENT_PX = 44;

const CURSOR_SVG = `<svg width="24" height="28" viewBox="0 0 24 28" aria-hidden="true"><path d="M5 2 L5 22.5 L10 18 L13.1 25.2 L16.8 23.6 L13.8 16.6 L20.5 16.2 Z"/></svg>`;

type Point = { x: number; y: number; page: HTMLElement };

/** `fading` marks retire after the tour; `pinned` marks stay until replaced. */
type Marks = "fading" | "pinned";
/** `scrolled` is the user taking the view back; follow scrolls wait until a new turn. */
type Attention = "following" | "scrolled";

export class AgentCursor {
  follow = true;
  private readonly el: HTMLDivElement;
  private queue: EditRegion[] = [];
  private current: EditRegion | null = null;
  private lastPoint: { x: number; y: number } | null = null;
  private readonly washes = new Map<EditRegion, HTMLElement>();
  private marks: Marks = "fading";
  private attention: Attention = "following";
  private phase: "live" | "destroyed" = "live";
  private stepTimer: number | null = null;
  private hitTimer: number | null = null;
  private retireTimer: number | null = null;
  private fadeTimer: number | null = null;
  private readonly removals = new Set<number>();
  private readonly observer: ResizeObserver | null;
  private observed: Element[] = [];
  private readonly observedSizes = new WeakMap<Element, string>();
  private readonly reduceMotion =
    typeof matchMedia === "function" ? matchMedia("(prefers-reduced-motion: reduce)") : null;

  constructor(private readonly pagesEl: HTMLElement) {
    this.el = document.createElement("div");
    this.el.className = "agent-cursor";
    this.el.innerHTML = CURSOR_SVG;
    this.pagesEl.addEventListener("wheel", this.onUserIntent, { passive: true });
    this.pagesEl.addEventListener("pointerdown", this.onUserIntent);
    this.pagesEl.addEventListener("keydown", this.onUserIntent);
    this.observer =
      typeof ResizeObserver !== "undefined" ? new ResizeObserver(() => this.onResize()) : null;
    this.observeTargets([this.pagesEl]);
  }

  /** Glide through fresh edit regions and wash each one. */
  point(regions: EditRegion[]): void {
    this.tour(regions, false);
  }

  /** Like the tour, but the marks stay until replaced, since a citation must not fade. */
  pin(regions: EditRegion[]): void {
    this.tour(regions, true);
  }

  private tour(regions: EditRegion[], pinned: boolean): void {
    if (this.phase === "destroyed" || regions.length === 0) return;
    this.marks = pinned ? "pinned" : "fading";
    this.remount();
    // A pinned tour is a deliberate jump: honour follow even after a scroll.
    if (pinned) this.attention = "following";
    this.paintWashes(regions, pinned);
    this.queue = sampleStops(regions);
    this.clearStep();
    this.clearHit();
    this.clearFade();
    this.step();
  }

  /** Re-append after a relayout rebuilt the page cards; keeps the last position. */
  remount(): void {
    if (this.phase === "destroyed") return;
    if (!this.el.isConnected) this.pagesEl.appendChild(this.el);
    this.reposition();
  }

  /** A new turn started: the user gets follow back until they scroll again. */
  turnStarted(): void {
    this.attention = "following";
    this.clearFade();
  }

  turnEnded(): void {
    if (this.queue.length === 0) this.scheduleFade(TURN_END_FADE_MS);
  }

  /** Drop pinned marks: the citation they belong to is no longer on screen. */
  unpin(): void {
    if (this.marks !== "pinned") return;
    this.marks = "fading";
    this.retireWashes(0);
  }

  resumeFollow(): void {
    this.attention = "following";
  }

  destroy(): void {
    this.phase = "destroyed";
    for (const timer of this.removals) clearTimeout(timer);
    this.removals.clear();
    this.clearStep();
    this.clearHit();
    this.clearFade();
    this.clearWashes();
    this.observer?.disconnect();
    this.pagesEl.removeEventListener("wheel", this.onUserIntent);
    this.pagesEl.removeEventListener("pointerdown", this.onUserIntent);
    this.pagesEl.removeEventListener("keydown", this.onUserIntent);
    this.el.remove();
  }

  private onUserIntent = (): void => {
    this.attention = "scrolled";
  };

  private step(): void {
    const next = this.queue.shift();
    if (!next) {
      if (this.marks === "fading") this.retireWashes(WASH_HOLD_MS);
      this.scheduleFade(IDLE_FADE_MS);
      return;
    }
    const point = this.pointFor(next);
    if (!point) {
      this.step();
      return;
    }
    const live = this.el.classList.contains("is-live");
    const duration = live && !this.reduceMotion?.matches ? this.glideDuration(point) : 0;
    this.moveTo(point, duration);
    this.el.classList.add("is-live");
    this.current = next;
    this.observeTargets([this.pagesEl, point.page]);
    if ((this.follow || this.marks === "pinned") && this.attention === "following") this.scrollIntoBand(point.y);
    // Flare on arrival, not on departure: the mark brightens under the tip.
    this.clearHit();
    this.hitTimer = window.setTimeout(() => {
      this.hitTimer = null;
      this.washes.get(next)?.classList.add("is-hit");
    }, duration);
    this.stepTimer = window.setTimeout(() => {
      this.stepTimer = null;
      this.step();
    }, duration + DWELL_MS);
  }

  private glideDuration(point: Point): number {
    if (!this.lastPoint) return MIN_GLIDE_MS;
    const distance = Math.hypot(point.x - this.lastPoint.x, point.y - this.lastPoint.y);
    return Math.round(Math.min(MAX_GLIDE_MS, Math.max(MIN_GLIDE_MS, distance * GLIDE_MS_PER_PX)));
  }

  private moveTo(point: Point, duration: number): void {
    this.el.style.transitionDuration = `${duration}ms, 320ms`;
    this.el.style.transform = `translate3d(${Math.round(point.x)}px, ${Math.round(point.y)}px, 0)`;
    this.lastPoint = { x: point.x, y: point.y };
  }

  /** Instant re-aim at the current region after zoom/resize/relayout. */
  private reposition(): void {
    if (!this.current || !this.el.isConnected) return;
    const point = this.pointFor(this.current);
    if (point) this.moveTo(point, 0);
  }

  private pointFor(region: EditRegion): Point | null {
    const page = this.pageFor(region.pageIndex);
    if (!page) return null;
    const pagesBox = this.pagesEl.getBoundingClientRect();
    const box = page.getBoundingClientRect();
    if (box.width <= 0 || box.height <= 0) return null;
    const left = box.left - pagesBox.left + this.pagesEl.scrollLeft;
    const top = box.top - pagesBox.top + this.pagesEl.scrollTop;
    const x = left + region.x * box.width + Math.min(TIP_INSET_PX, (region.w * box.width) / 2);
    const y =
      top + region.y * box.height + Math.min((region.h * box.height) / 2, TIP_MAX_DESCENT_PX);
    return { x, y, page };
  }

  /** The page surface: one canvas, or a tile grid in the tiled viewer. */
  private pageFor(pageIndex: number): HTMLElement | null {
    return this.pagesEl.querySelector<HTMLElement>(
      `.page-card[data-index="${pageIndex}"] .page-shell > .page`,
    );
  }

  /**
   * Seeds sizes first, since ResizeObserver fires on every `observe`; only a real change re-aims.
   */
  private observeTargets(targets: Element[]): void {
    if (!this.observer) return;
    this.observer.disconnect();
    this.observed = targets;
    for (const el of targets) {
      this.observedSizes.set(el, sizeKey(el));
      this.observer.observe(el);
    }
  }

  private onResize(): void {
    let changed = false;
    for (const el of this.observed) {
      const key = sizeKey(el);
      if (this.observedSizes.get(el) !== key) {
        this.observedSizes.set(el, key);
        changed = true;
      }
    }
    if (changed) this.reposition();
  }

  private scrollIntoBand(contentY: number): void {
    const view = this.pagesEl.clientHeight;
    if (view <= 0) return;
    const rel = contentY - this.pagesEl.scrollTop;
    if (rel >= view * BAND_TOP && rel <= view * BAND_BOTTOM) return;
    this.pagesEl.scrollTo({
      top: Math.max(0, contentY - view * SCROLL_ANCHOR),
      behavior: this.reduceMotion?.matches ? "auto" : "smooth",
    });
  }

  /**
   * Marks every region for the whole tour, so the last stop is still lit when the cursor reaches it.
   */
  private paintWashes(regions: EditRegion[], pinned = false): void {
    this.clearWashes();
    for (const region of regions) {
      const shell = this.pagesEl.querySelector<HTMLElement>(
        `.page-card[data-index="${region.pageIndex}"] .page-shell`,
      );
      if (!shell) continue;
      const wash = document.createElement("div");
      wash.className = pinned ? "edit-wash is-pinned" : "edit-wash";
      wash.style.left = `${(region.x * 100).toFixed(3)}%`;
      wash.style.top = `${(region.y * 100).toFixed(3)}%`;
      wash.style.width = `${(region.w * 100).toFixed(3)}%`;
      wash.style.height = `${(region.h * 100).toFixed(3)}%`;
      shell.appendChild(wash);
      this.washes.set(region, wash);
      requestAnimationFrame(() => wash.classList.add("is-in"));
    }
  }

  private retireWashes(delay: number): void {
    if (this.washes.size === 0) return;
    const marks = [...this.washes.values()];
    this.washes.clear();
    this.clearRetire();
    this.retireTimer = window.setTimeout(() => {
      this.retireTimer = null;
      for (const wash of marks) wash.classList.remove("is-in");
      const removal = window.setTimeout(() => {
        this.removals.delete(removal);
        for (const wash of marks) wash.remove();
      }, WASH_OUT_MS);
      this.removals.add(removal);
    }, delay);
  }

  private clearWashes(): void {
    this.clearRetire();
    for (const wash of this.washes.values()) wash.remove();
    this.washes.clear();
  }

  private scheduleFade(delay: number): void {
    this.clearFade();
    this.fadeTimer = window.setTimeout(() => {
      this.fadeTimer = null;
      this.el.classList.remove("is-live");
    }, delay);
  }

  private clearStep(): void {
    if (this.stepTimer != null) {
      clearTimeout(this.stepTimer);
      this.stepTimer = null;
    }
  }

  private clearHit(): void {
    if (this.hitTimer != null) {
      clearTimeout(this.hitTimer);
      this.hitTimer = null;
    }
  }

  private clearRetire(): void {
    if (this.retireTimer != null) {
      clearTimeout(this.retireTimer);
      this.retireTimer = null;
    }
  }

  private clearFade(): void {
    if (this.fadeTimer != null) {
      clearTimeout(this.fadeTimer);
      this.fadeTimer = null;
    }
  }
}

function sizeKey(el: Element): string {
  const box = el.getBoundingClientRect();
  return `${Math.round(box.width)}x${Math.round(box.height)}`;
}

/** First, last, and an even spread between: shows the extent of a bulk edit. */
function sampleStops(regions: EditRegion[]): EditRegion[] {
  if (regions.length <= MAX_STOPS) return [...regions];
  const stops: EditRegion[] = [];
  for (let i = 0; i < MAX_STOPS; i++) {
    stops.push(regions[Math.round((i * (regions.length - 1)) / (MAX_STOPS - 1))]);
  }
  return stops;
}
