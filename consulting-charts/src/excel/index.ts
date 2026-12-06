/**
 * Excel links, headless: charts built from a workbook range, linked so a later workbook updates them,
 * and unlinked again. Node-safe; it reads ranges with the same parser as the editor's datasheet.
 */
import type { PowerPointPresentation } from "@reductoai/pptx/officejs";
import type { Workbook } from "@reductoai/xlsx";
import {
  DEFAULT_BUBBLE_MATRIX,
  DEFAULT_GANTT,
  DEFAULT_MEKKO,
  DEFAULT_PIE,
  DEFAULT_SANKEY,
  DEFAULT_STACKED_COLUMN,
  DEFAULT_TABLE,
  DEFAULT_TORNADO,
  DEFAULT_WATERFALL,
  DEFAULT_AGENDA,
  DEFAULT_PROCESS_FLOW,
  DEFAULT_HARVEY_BALL,
  type SheetRange,
  type SymbolState,
} from "../core/components/index.ts";
import {
  insertChart,
  readCharts,
  updateChart,
  sampleFree,
  type InsertChartOptions,
  type PlacedChart,
} from "../core/insert.ts";
import type { SpecKind, ChartSpec } from "../core/spec.ts";
import { workbookToState, type ChartKind } from "../sheet/datasheet.ts";

const DEFAULTS: Partial<Record<SpecKind, object>> = {
  stackedColumn: DEFAULT_STACKED_COLUMN,
  waterfall: DEFAULT_WATERFALL,
  mekko: DEFAULT_MEKKO,
  gantt: DEFAULT_GANTT,
  tornado: DEFAULT_TORNADO,
  bubble: DEFAULT_BUBBLE_MATRIX,
  sankey: DEFAULT_SANKEY,
  table: DEFAULT_TABLE,
  agenda: DEFAULT_AGENDA,
  processFlow: DEFAULT_PROCESS_FLOW,
  pie: DEFAULT_PIE,
};

const col = (letters: string) =>
  [...letters].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;

/** `Sheet1!A1:C3` (or `A1:C3` on the first sheet) as a 0-based sheet range. */
export function parseRange(wb: Workbook, ref: string): SheetRange {
  const m = /^(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/i.exec(ref.trim());
  if (!m) throw new Error(`"${ref}" is not a range like Sheet1!A1:C3`);
  const names = wb.sheetNames();
  const sheet = m[1] ? names.indexOf(m[1]) : 0;
  if (sheet < 0) throw new Error(`No sheet "${m[1]}"; the workbook has ${names.join(", ")}`);
  const [c1, c2] = [col(m[2]!.toUpperCase()), col(m[4]!.toUpperCase())];
  return { sheet, r1: +m[3]! - 1, c1, r2: +m[5]! - 1, c2 };
}

/** A chart spec read from a workbook range, as from a pasted or linked Excel block. */
export function specFromRange(
  kind: SpecKind,
  wb: Workbook,
  ref: string,
  prev?: object,
): ChartSpec {
  if (kind === "symbol")
    return {
      kind,
      state: symbolFromCell(cellValue(wb, ref), prev as SymbolState | undefined),
    } as ChartSpec;
  const base = DEFAULTS[kind];
  if (!base) throw new Error(`A ${kind} has no datasheet`);
  const read = workbookToState(
    `reducto.${kind}` as ChartKind,
    wb,
    parseRange(wb, ref),
    (prev ?? sampleFree(base)) as never,
  );
  if (!read.state)
    throw new Error(
      `${ref} does not read as a ${kind}: ${read.problems.map((p) => p.text).join("; ")}`,
    );
  const { datasheet: _sheet, ...state } = read.state as Record<string, unknown>;
  return { kind, state } as ChartSpec;
}

/** Where a linked chart's data comes from: a workbook by name and a range in it. */
export type ExcelLink = { name: string; range: string };
type LinkTable = Record<
  string,
  ExcelLink &
    (
      | { kind: SpecKind }
      | { kind: "text"; slide: number; shape: string; template: string }
    )
>;
const LINKS = "CHART_LINKS";

function links(deck: PowerPointPresentation): LinkTable {
  const raw = deck.tags.items.find((t) => t.key === LINKS)?.value;
  return raw ? JSON.parse(raw) : {};
}
const saveLinks = (deck: PowerPointPresentation, table: LinkTable) =>
  deck.tags.add(LINKS, JSON.stringify(table));

/** Inserts a chart read from a workbook range and remembers the link, so `updateLinks` refreshes it. */
export async function insertLinkedChart(
  deck: PowerPointPresentation,
  kind: SpecKind,
  source: ExcelLink & { workbook: Workbook },
  extra: Record<string, unknown> = {},
  options: InsertChartOptions = {},
): Promise<PlacedChart> {
  const spec = specFromRange(kind, source.workbook, source.range);
  const placed = await insertChart(
    deck,
    { kind, state: { ...spec.state, ...extra } } as ChartSpec,
    options,
  );
  saveLinks(deck, {
    ...links(deck),
    [placed.id]: { kind, name: source.name, range: source.range },
  });
  return placed;
}

/** The links in a deck, by chart id. */
export function listLinks(deck: PowerPointPresentation): LinkTable {
  return links(deck);
}

/** Redraws every chart linked to one of `books` (by name) from its range; returns how many it updated. */
export async function updateLinks(
  deck: PowerPointPresentation,
  books: Record<string, Workbook>,
): Promise<number> {
  const table = links(deck);
  const charts = readCharts(deck);
  let n = 0;
  for (const [id, link] of Object.entries(table)) {
    const wb = books[link.name];
    if (wb && link.kind === "text") {
      const shape = deck.slides.items[link.slide]?.shapes.items.find((s) => s.id === link.shape);
      if (!shape) continue;
      shape.textFrame.textRange.text = link.template.replace(
        "{}",
        cellText(cellValue(wb, link.range)),
      );
      n++;
      continue;
    }
    const found = charts.find((c) => c.id === id);
    if (!wb || !found || link.kind === "text") continue;
    const spec = specFromRange(link.kind, wb, link.range, found.state);
    await updateChart(deck, id, spec.state as Record<string, unknown>);
    n++;
  }
  return n;
}

/** Break Link: the chart keeps its data but no longer follows the workbook. */
export function breakLink(deck: PowerPointPresentation, id: string): void {
  const { [id]: _gone, ...rest } = links(deck);
  saveLinks(deck, rest);
}

/** The value of a range's top-left cell. */
function cellValue(wb: Workbook, ref: string): unknown {
  const r = parseRange(wb, ref.includes(":") ? ref : `${ref}:${ref.split("!").pop()}`);
  wb.settle();
  return wb.sheet(r.sheet).value(r.r1, r.c1);
}

const cellText = (v: unknown) =>
  v == null ? "" : typeof v === "number" ? String(+v.toPrecision(12)) : String(v);

/** A cell read into a symbol: a number 0–1 (or 0–100%) is a Harvey ball, else a checkbox mark. */
function symbolFromCell(v: unknown, prev?: SymbolState): SymbolState {
  const base = prev ?? DEFAULT_HARVEY_BALL;
  if (typeof v === "number") {
    const share = v > 1 ? v / 100 : v;
    return { ...base, kind: "harvey", fill: Math.round(Math.max(0, Math.min(1, share)) * 4) / 4 };
  }
  const t = String(v ?? "")
    .trim()
    .toLowerCase();
  const mark = ["x", "✗", "false", "no", "0"].includes(t) ? "cross" : t === "" ? "empty" : "check";
  return { ...base, kind: "check", mark };
}

/** Links a text shape to one cell: \`template\`'s \`{}\` takes the cell's value at each \`updateLinks\`. */
export function linkText(
  deck: PowerPointPresentation,
  shape: { id: string },
  link: ExcelLink,
  template = "{}",
): string {
  const slide = deck.slides.items.findIndex((s) => s.shapes.items.some((x) => x.id === shape.id));
  if (slide < 0) throw new Error("The shape is not on any slide of this deck");
  const id = `text:${shape.id}`;
  saveLinks(deck, {
    ...links(deck),
    [id]: { kind: "text", name: link.name, range: link.range, slide, shape: shape.id, template },
  });
  return id;
}

/** Alternate source: every link to workbook \`from\` now reads workbook \`to\`. */
export function relinkWorkbook(deck: PowerPointPresentation, from: string, to: string): number {
  const table = links(deck);
  let n = 0;
  for (const link of Object.values(table)) if (link.name === from) ((link.name = to), n++);
  saveLinks(deck, table);
  return n;
}
