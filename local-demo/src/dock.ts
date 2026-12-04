import { useState, useSyncExternalStore } from "react";

export type Dock = "top" | "bottom" | "left" | "right";

export const DOCKS: readonly Dock[] = ["top", "bottom", "left", "right"];

const KEY = "sheet-dock:dock";

const isDock = (value: unknown): value is Dock => DOCKS.includes(value as Dock);

function stored(): Dock {
  const value = localStorage.getItem(KEY);
  return isDock(value) ? value : "top";
}

export function nextDock(dock: Dock): Dock {
  return DOCKS[(DOCKS.indexOf(dock) + 1) % DOCKS.length]!;
}

export function useDock(): [Dock, (dock: string | null) => void] {
  const [dock, setDock] = useState(stored);
  const move = (next: string | null): void => {
    if (!isDock(next) || next === dock) return;
    localStorage.setItem(KEY, next);
    setDock(next);
  };
  return [dock, move];
}

export function useMedia(query: string): boolean {
  return useSyncExternalStore(
    (notify) => {
      const list = matchMedia(query);
      list.addEventListener("change", notify);
      return () => list.removeEventListener("change", notify);
    },
    () => matchMedia(query).matches,
  );
}

export const NARROW = "(max-width: 720px)";

export const JOINED = "(min-width: 1140px)";
