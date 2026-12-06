import { Workbook } from "@reductoai/xlsx";
import { readWorkbook } from "./datasheet-store.ts";
import {
  dataKey,
  detectRange,
  fitIfUnsized,
  freshWorkbook,
  isOldLayout,
  workbookToState,
  type AnyChartState,
  type ChartKind,
  type SeededSheet,
} from "../sheet/datasheet.ts";

/**
 * The chart's workbook from the deck (else from this browser, for a deck saved before charts carried it), unless
 * its block no longer reads as the chart's data; then a fresh sheet with live Excel formulas built from the state.
 * `legacy`: the workbook came from this browser, so the deck does not hold it yet.
 */
export async function loadWorkbook(
  kind: ChartKind,
  state: AnyChartState,
  carried: Uint8Array | undefined,
): Promise<SeededSheet & { legacy: boolean }> {
  const saved = state.datasheet;
  const legacy = saved?.id && !carried ? await readWorkbook(saved.id).catch(() => null) : null;
  const bytes = saved ? (carried ?? legacy) : null;
  const workbook = saved && bytes ? Workbook.open(bytes) : null;
  if (saved && workbook && !isOldLayout(kind, workbook, saved.range)) {
    const read = workbookToState(kind, workbook, saved.range, state);
    if (!read.state || dataKey(kind, read.state) === dataKey(kind, state)) {
      fitIfUnsized(workbook);
      return { workbook, range: saved.range, legacy: !carried };
    }
  }
  const fresh = freshWorkbook(kind, state);
  return { workbook: fresh, range: detectRange(fresh), legacy: false };
}
