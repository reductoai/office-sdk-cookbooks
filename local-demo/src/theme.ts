import { useSyncExternalStore } from "react";

export type ThemeChoice = "system" | "light" | "dark";
export type Scheme = "light" | "dark";

export const THEMES: readonly ThemeChoice[] = ["system", "light", "dark"];

const KEY = "sheet-dock:theme";
const CANVAS_KEY = "sheet-dock:dark-canvas";
const DARK = "(prefers-color-scheme: dark)";
const META = { light: "#ffffff", dark: "#17181c" } satisfies Record<Scheme, string>;

const listeners = new Set<() => void>();

const isChoice = (value: unknown): value is ThemeChoice => THEMES.includes(value as ThemeChoice);

function readChoice(): ThemeChoice {
  const value = localStorage.getItem(KEY);
  return isChoice(value) ? value : "system";
}

const readDarkCanvas = (): boolean => localStorage.getItem(CANVAS_KEY) !== "off";

let choice = readChoice();
let darkCanvas = readDarkCanvas();

const resolve = (from: ThemeChoice): Scheme =>
  from === "system" ? (matchMedia(DARK).matches ? "dark" : "light") : from;

let scheme = resolve(choice);
let canvasScheme: Scheme = scheme === "dark" && darkCanvas ? "dark" : "light";

function paint(): void {
  const root = document.documentElement;
  root.dataset.theme = scheme;
  root.dataset.canvas = canvasScheme;
  document.querySelector('meta[name="theme-color"]')?.setAttribute("content", META[scheme]);
}

function update(): void {
  scheme = resolve(choice);
  canvasScheme = scheme === "dark" && darkCanvas ? "dark" : "light";
  paint();
  listeners.forEach((notify) => notify());
}

paint();
matchMedia(DARK).addEventListener("change", update);
addEventListener("storage", (event) => {
  if (event.key !== KEY && event.key !== CANVAS_KEY) return;
  choice = readChoice();
  darkCanvas = readDarkCanvas();
  update();
});

export function setTheme(next: string | null): void {
  if (!isChoice(next) || next === choice) return;
  choice = next;
  localStorage.setItem(KEY, next);
  update();
}

/** Word's "dark page" switch: off keeps pages and sheets white under a dark theme. */
export function setDarkCanvas(next: boolean): void {
  darkCanvas = next;
  localStorage.setItem(CANVAS_KEY, next ? "on" : "off");
  update();
}

const subscribe = (notify: () => void): (() => void) => {
  listeners.add(notify);
  return () => listeners.delete(notify);
};

export const useThemeChoice = (): ThemeChoice => useSyncExternalStore(subscribe, () => choice);

export const useScheme = (): Scheme => useSyncExternalStore(subscribe, () => scheme);

export const useDarkCanvas = (): boolean => useSyncExternalStore(subscribe, () => darkCanvas);

/** How document content paints: dark only under a dark theme with dark pages on. */
export const useCanvasScheme = (): Scheme => useSyncExternalStore(subscribe, () => canvasScheme);
