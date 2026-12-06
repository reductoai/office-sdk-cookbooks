import type { Problem, SheetRange } from "../sheet/datasheet.ts";

type Cell = NonNullable<Problem["at"]>;

/** What the datasheet shares with the inspector: its block, its problems and the actions on them. */
class DatasheetBus {
  problems = $state.raw<Problem[]>([]);
  range = $state.raw<SheetRange | null>(null);
  address = $state("");
  importFile: ((file: File) => void) | null = null;
  reveal: ((at: Cell) => void) | null = null;
}

export const datasheetBus = new DatasheetBus();
