export type ThemeChoice = "system" | "light" | "dark";
export type Scheme = "light" | "dark";

export const THEMES: readonly ThemeChoice[] = ["system", "light", "dark"];

/* index.html reads the same keys before the first paint. */
const KEY = "office:theme";
const CANVAS_KEY = "office:dark-canvas";
const DARK = "(prefers-color-scheme: dark)";
const META = { light: "#ffffff", dark: "#17181c" } satisfies Record<Scheme, string>;

const isChoice = (value: unknown): value is ThemeChoice => THEMES.includes(value as ThemeChoice);

function read(key: string): string | null {
  try {
    return localStorage.getItem(key);
  } catch {
    return null;
  }
}

function write(key: string, value: string): void {
  try {
    localStorage.setItem(key, value);
  } catch {
    // Private mode: the choice lasts for this page only.
  }
}

const readChoice = (): ThemeChoice => {
  const value = read(KEY);
  return isChoice(value) ? value : "system";
};

const readDarkCanvas = (): boolean => read(CANVAS_KEY) !== "off";

class Theme {
  choice = $state(readChoice());
  /** Word's "dark page" switch: off keeps pages and sheets white under a dark theme. */
  darkCanvas = $state(readDarkCanvas());
  #systemDark = $state(matchMedia(DARK).matches);

  readonly scheme: Scheme = $derived(this.choice === "system" ? (this.#systemDark ? "dark" : "light") : this.choice);
  /** How document content paints: dark only under a dark theme with dark pages on. */
  readonly canvas: Scheme = $derived(this.scheme === "dark" && this.darkCanvas ? "dark" : "light");

  constructor() {
    matchMedia(DARK).addEventListener("change", (event) => {
      this.#systemDark = event.matches;
      this.paint();
    });
    addEventListener("storage", (event) => {
      if (event.key !== KEY && event.key !== CANVAS_KEY) return;
      this.choice = readChoice();
      this.darkCanvas = readDarkCanvas();
      this.paint();
    });
    this.paint();
  }

  set(next: string | null): void {
    if (!isChoice(next) || next === this.choice) return;
    this.choice = next;
    write(KEY, next);
    this.paint();
  }

  setDarkCanvas(next: boolean): void {
    this.darkCanvas = next;
    write(CANVAS_KEY, next ? "on" : "off");
    this.paint();
  }

  private paint(): void {
    const root = document.documentElement;
    root.dataset.theme = this.scheme;
    root.dataset.canvas = this.canvas;
    document.querySelector('meta[name="theme-color"]')?.setAttribute("content", META[this.scheme]);
  }
}

export const theme = new Theme();
