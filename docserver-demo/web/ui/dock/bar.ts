import { getContext, setContext, type Snippet } from "svelte";
import type { LucideIcon } from "@lucide/svelte";
import type { TooltipController } from "@ui-sdk/svelte/tooltip";
import type { Dock } from "../../lib/dock.svelte.ts";

export type { LucideIcon };

/** What every dock toolbar gets from its shell: where it sits, and whether it has room for labels. */
export type BarPlace = { dock: Dock; labels?: boolean; lead?: Snippet; trail?: Snippet };

export type Bar = { readonly dock: Dock; readonly labels: boolean; readonly tip: TooltipController<string> };

const KEY = Symbol("dock-bar");

export function provideBar(bar: Bar): void {
  setContext(KEY, bar);
}

export function useBar() {
  const bar = getContext<Bar | undefined>(KEY);
  if (!bar) throw new Error("A toolbar item sits outside DockFrame");
  return {
    get dock() {
      return bar.dock;
    },
    get labels() {
      return bar.labels;
    },
    tip: bar.tip,
    get vertical() {
      return bar.dock === "left" || bar.dock === "right";
    },
    get compact() {
      return !bar.labels && bar.dock !== "top";
    },
  };
}

export const TIP_SIDE = { top: "bottom", bottom: "top", left: "right", right: "left" } as const;
export const MENU_SIDE = TIP_SIDE;

export const SWATCHES = [
  { hex: "#000000", label: "Black" },
  { hex: "#FFFFFF", label: "White" },
  { hex: "#44546A", label: "Blue-Gray" },
  { hex: "#4472C4", label: "Blue" },
  { hex: "#ED7D31", label: "Orange" },
  { hex: "#A5A5A5", label: "Gray" },
  { hex: "#FFC000", label: "Gold" },
  { hex: "#70AD47", label: "Green" },
  { hex: "#C00000", label: "Dark Red" },
  { hex: "#FF0000", label: "Red" },
  { hex: "#FFFF00", label: "Yellow" },
  { hex: "#92D050", label: "Light Green" },
  { hex: "#00B050", label: "Green 2" },
  { hex: "#00B0F0", label: "Light Blue" },
  { hex: "#0070C0", label: "Dark Blue" },
  { hex: "#7030A0", label: "Purple" },
] as const;

export type Swatch = { hex: string; label: string; value?: string };

export const valueIn = <V extends string>(items: readonly { value: V }[], value: unknown): V | undefined =>
  items.find((item) => item.value === value)?.value;
