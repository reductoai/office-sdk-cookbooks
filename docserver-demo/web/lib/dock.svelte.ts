export type Dock = "top" | "bottom" | "left" | "right";

export const DOCKS: readonly Dock[] = ["top", "bottom", "left", "right"];

const KEY = "office:dock";

const isDock = (value: unknown): value is Dock => DOCKS.includes(value as Dock);

function stored(): Dock {
  try {
    const value = localStorage.getItem(KEY);
    return isDock(value) ? value : "top";
  } catch {
    return "top";
  }
}

export const nextDock = (dock: Dock): Dock => DOCKS[(DOCKS.indexOf(dock) + 1) % DOCKS.length]!;

/** Where the format toolbar sits, kept across files and visits. */
class DockPlace {
  current = $state<Dock>(stored());

  move(next: string | null): void {
    if (!isDock(next) || next === this.current) return;
    try {
      localStorage.setItem(KEY, next);
    } catch {
      // Private mode: the place lasts for this page only.
    }
    this.current = next;
  }
}

export const dock = new DockPlace();

export const NARROW = "(max-width: 720px)";

export const JOINED = "(min-width: 1140px)";
