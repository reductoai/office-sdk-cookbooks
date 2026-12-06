import { Workbook } from "@reductoai/xlsx";
import { ExcelWorkbook } from "@reductoai/xlsx/officejs";
import {
  cellKey,
  isCheckValue,
  isHarveyGlyph,
  RATINGS,
  ratingOf,
  resolveKind,
  type AgendaState,
  type LogoWallState,
  type ProcessFlowState,
  type PieState,
  type BubbleMatrixState,
  type GanttRowKind,
  type GanttState,
  type MekkoState,
  type SankeyState,
  type SheetRange,
  type StackedColumnState,
  type TableColumn,
  type TableState,
  type TableValue,
  type TornadoState,
  type WaterfallState,
  chartTitle,
} from "../core/components/index.ts";

export type ChartKind =
  | "reducto.stackedColumn"
  | "reducto.waterfall"
  | "reducto.mekko"
  | "reducto.gantt"
  | "reducto.tornado"
  | "reducto.bubble"
  | "reducto.sankey"
  | "reducto.table"
  | "reducto.agenda"
  | "reducto.logo-wall"
  | "reducto.processFlow"
  | "reducto.pie";

type StateByKind = {
  "reducto.stackedColumn": StackedColumnState;
  "reducto.waterfall": WaterfallState;
  "reducto.mekko": MekkoState;
  "reducto.gantt": GanttState;
  "reducto.tornado": TornadoState;
  "reducto.bubble": BubbleMatrixState;
  "reducto.sankey": SankeyState;
  "reducto.table": TableState;
  "reducto.agenda": AgendaState;
  "reducto.logo-wall": LogoWallState;
  "reducto.processFlow": ProcessFlowState;
  "reducto.pie": PieState;
};

export type StateOf<K extends ChartKind> = StateByKind[K];

export type AnyChartState = StateByKind[ChartKind];

export type { SheetRange };

export function colLetter(idx: number): string {
  let n = idx + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

type Sheet = ReturnType<ExcelWorkbook["worksheets"]["getItemAt"]>;

const FIT_PAD_PT = 12;
const FIT_MIN_PT = 44;
const FIT_MAX_PT = 240;

/** Best-fit every used column, then add padding so values do not touch the gridlines. */
function fitColumns(sheet: Sheet): void {
  const used = sheet.getUsedRange(true);
  used.format.autofitColumns();
  for (let c = used.columnIndex; c < used.columnIndex + used.columnCount; c++) {
    const col = sheet.getRangeByIndexes(0, c, 1, 1).format;
    const fit = col.columnWidth ?? 0;
    col.columnWidth = Math.min(FIT_MAX_PT, Math.max(FIT_MIN_PT, fit + FIT_PAD_PT));
  }
}

/** Fits a saved sheet whose columns all still have the standard width. */
export function fitIfUnsized(wb: Workbook): void {
  const sheet = new ExcelWorkbook(wb).worksheets.getItemAt(0);
  const used = sheet.getUsedRange(true);
  const unsized = sheet.getRangeByIndexes(0, used.columnIndex, 1, used.columnCount).format
    .useStandardWidth;
  if (unsized) fitColumns(sheet);
}

export type SeededSheet = { workbook: Workbook; range: SheetRange };

/** The name of the workbook a chart carries in the deck. */
export const DATASHEET_FILE = "datasheet.xlsx";

/** The category row and series column fills. */
const CATEGORY_FILL = "#FFCB99";
const SERIES_FILL = "#FFEFDF";
const LINE_FILL = "#FFDDBB";
/** Rows and columns past the data that keep the fill, to show where a new series or category goes. */
const GUIDE_CELLS = 3;
const CORNER = { category: "Category", series: "Series" };
const CORNER_MIN_PT = 72;
const CORNER_ROW_PT = 26;
const CORNER_INK = "#7A5230";
const CORNER_LINE = "#D9A06B";
/** A zero-width word: distributed text pushes the real word to the far end of its line. */
const SPACER = "\u200B";

/** Edit Data Layout's optional rows under the categories, top to bottom. */
const LINE_LABEL = { width: "Width", base: "100%=" } as const;
export type GridLine = keyof typeof LINE_LABEL;
const LINE_ORDER = Object.keys(LINE_LABEL) as GridLine[];

/** Bar charts run categories down column A; column charts run them along row 1. */
function transposedByDefault(kind: ChartKind, state: AnyChartState): boolean {
  if (kind === "reducto.tornado") return true;
  return kind === "reducto.stackedColumn" && (state as StackedColumnState).orientation === "bar";
}

/** How a chart's grid sits in its sheet: transposed runs categories down column A. */
export type GridLayout = { transposed: boolean; lines: GridLine[] };

type GridCell = string | number | boolean;
type GridSeries = { name: string; cells: GridCell[] };
type Origin = { sheet: Sheet; r1: number; c1: number; transposed: boolean };

/** A header cell's lines, without the corner's spacers. */
function headLines(v: unknown): string[] {
  if (typeof v !== "string") return [];
  return v
    .replaceAll(SPACER, "")
    .split("\n")
    .map((l) => l.trim());
}

const headText = (v: unknown) => headLines(v)[0] ?? "";

/** The optional row a header cell names; a corner names it on either line. */
const lineOf = (v: unknown) => LINE_ORDER.find((k) => headLines(v).includes(LINE_LABEL[k]));

/** Reads the grid's orientation and optional rows from its header cells. */
export function gridLayout(wb: Workbook, range: SheetRange): GridLayout {
  if (range.sheet >= wb.sheetCount) return { transposed: false, lines: [] };
  const sheet = wb.sheet(range.sheet);
  const at = (r: number, c: number): unknown => sheet.value(range.r1 + r, range.c1 + c);
  const scan = (across: boolean) => {
    const lines: GridLine[] = [];
    for (let i = 1; i <= LINE_ORDER.length; i++) {
      const line = lineOf(across ? at(0, i) : at(i, 0));
      if (!line) break;
      lines.push(line);
    }
    return lines;
  };
  const down = scan(false);
  if (down.length > 0) return { transposed: false, lines: down };
  const across = scan(true);
  if (across.length > 0) return { transposed: true, lines: across };
  return { transposed: headText(at(0, 0)) === CORNER.series, lines: [] };
}

/** Rows of the grid, series top segment first, laid into the sheet's orientation. */
function toSheet<T>(rows: T[][], transposed: boolean, head: number): T[][] {
  if (!transposed) return rows;
  // Transposed series run bottom segment first, so the sheet still reads in the chart's order.
  const ordered = [...rows.slice(0, head), ...rows.slice(head).reverse()];
  return ordered[0]!.map((_, c) => ordered.map((row) => row[c]!));
}

function fromSheet<T>(cells: T[][], transposed: boolean, head: number): T[][] {
  if (!transposed) return cells;
  const rows = cells[0]!.map((_, c) => cells.map((row) => row[c]!));
  return [...rows.slice(0, head), ...rows.slice(head).reverse()];
}

/** A block addressed as the unflipped grid: row 0 holds the categories, column 0 the series names. */
function area(o: Origin, r: number, c: number, h = 1, w = 1) {
  return o.transposed
    ? o.sheet.getRangeByIndexes(o.r1 + c, o.c1 + r, w, h)
    : o.sheet.getRangeByIndexes(o.r1 + r, o.c1 + c, h, w);
}

/** A header cell names its row; transposed, it names its column from the bottom left. */
function headerLabel(o: Origin, r: number, text: string): void {
  const cell = area(o, r, 0);
  cell.values = [[text]];
  cell.format.font.size = 8;
  cell.format.font.color = CORNER_INK;
  cell.format.horizontalAlignment = o.transposed ? "Left" : "Right";
  cell.format.verticalAlignment = o.transposed ? "Bottom" : "Top";
}

/**
 * The corner where the categories meet the series names: a diagonal with one name at the top right and the other
 * at the bottom left. Distributed text keeps them in their corners at any column width.
 */
function cornerLabel(o: Origin, r: number, top: string, bottom: string): void {
  const cell = area(o, r, 0);
  cell.values = [[`${SPACER} ${top}\n${bottom} ${SPACER}`]];
  cell.format.font.size = 8;
  cell.format.font.color = CORNER_INK;
  cell.format.wrapText = true;
  cell.format.horizontalAlignment = "Distributed";
  cell.format.verticalAlignment = "Distributed";
  const diagonal = cell.format.borders.getItem("DiagonalDown");
  diagonal.style = "Continuous";
  diagonal.color = CORNER_LINE;
  cell.format.rowHeight = CORNER_ROW_PT;
  const column = cell.format;
  column.columnWidth = Math.max(CORNER_MIN_PT, column.columnWidth ?? 0);
}

/** The fills, with guide cells past the data, and the header labels. */
function styleGrid(o: Origin, categories: number, series: number, lines: GridLine[]): void {
  const head = 1 + lines.length;
  area(o, 0, 0).format.fill.color = CATEGORY_FILL;
  const cats = area(o, 0, 1, 1, categories + GUIDE_CELLS).format;
  cats.fill.color = CATEGORY_FILL;
  cats.horizontalAlignment = o.transposed ? "Left" : "Center";
  lines.forEach((_, i) => {
    area(o, 1 + i, 0, 1, categories + 1 + GUIDE_CELLS).format.fill.color = LINE_FILL;
    area(o, 1 + i, 1, 1, categories + GUIDE_CELLS).format.horizontalAlignment = "Right";
  });
  const names = area(o, head, 0, series + GUIDE_CELLS, 1).format;
  names.fill.color = SERIES_FILL;
  names.horizontalAlignment = o.transposed ? "Center" : "Left";
  if (series > 0 && categories > 0)
    area(o, head, 1, series, categories).format.horizontalAlignment = "Right";
  const labels = [CORNER.category, ...lines.map((l) => LINE_LABEL[l])];
  labels.slice(0, -1).forEach((text, r) => headerLabel(o, r, text));
  const last = labels.at(-1)!;
  if (o.transposed) cornerLabel(o, head - 1, CORNER.series, last);
  else cornerLabel(o, head - 1, last, CORNER.series);
}

/** Writes grid rows (categories, optional rows, series top first) into the sheet's orientation and styles them. */
function writeGrid(o: Origin, rows: GridCell[][], lines: GridLine[], formats?: string[][]): void {
  const head = 1 + lines.length;
  const cells = toSheet(rows, o.transposed, head);
  const block = o.sheet.getRangeByIndexes(o.r1, o.c1, cells.length, cells[0]!.length);
  block.formulas = cells;
  if (formats) block.numberFormat = toSheet(formats, o.transposed, head);
  styleGrid(o, rows[0]!.length - 1, rows.length - head, lines);
}

/**
 * The datasheet: categories along row 1, one series per row below, with series names in column A. Rows
 * run in sheet order, the top segment first, so the first series (the bottom one) is the last row.
 */
function seedSeriesGrid(
  sheet: Sheet,
  categories: string[],
  stacked: GridSeries[],
  opts: { transposed?: boolean; lines?: Partial<Record<GridLine, (number | undefined)[]>> } = {},
): void {
  const lines = LINE_ORDER.filter((l) => opts.lines?.[l]);
  const rows: GridCell[][] = [
    ["", ...categories],
    ...lines.map((l) => ["", ...categories.map((_, i) => opts.lines?.[l]?.[i] ?? "")]),
    ...[...stacked].reverse().map((x) => [x.name, ...x.cells]),
  ];
  writeGrid({ sheet, r1: 0, c1: 0, transposed: opts.transposed ?? false }, rows, lines);
}

/**
 * Edit Data Layout and Transpose Rows and Columns, in a copy of the workbook: adds or removes an optional row, or
 * swaps rows and columns. Cells keep their formulas and number formats.
 */
export function relayoutGrid(
  wb: Workbook,
  range: SheetRange,
  change: { line?: GridLine; transpose?: boolean },
): SeededSheet {
  const copy = Workbook.open(wb.save());
  const sheet = new ExcelWorkbook(copy).worksheets.getItemAt(range.sheet);
  const now = gridLayout(copy, range);
  const h = range.r2 - range.r1 + 1;
  const w = range.c2 - range.c1 + 1;
  const block = sheet.getRangeByIndexes(range.r1, range.c1, h, w);
  const rows = fromSheet(block.formulas, now.transposed, 1 + now.lines.length);
  const formats = fromSheet(block.numberFormat, now.transposed, 1 + now.lines.length);
  const lines = [...now.lines];
  if (change.line) {
    const at = lines.indexOf(change.line);
    if (at >= 0) {
      lines.splice(at, 1);
      rows.splice(1 + at, 1);
      formats.splice(1 + at, 1);
    } else {
      lines.push(change.line);
      lines.sort((a, b) => LINE_ORDER.indexOf(a) - LINE_ORDER.indexOf(b));
      const row = 1 + lines.indexOf(change.line);
      rows.splice(
        row,
        0,
        rows[0]!.map(() => ""),
      );
      formats.splice(
        row,
        0,
        formats[0]!.map(() => "General"),
      );
    }
  }
  const transposed = change.transpose ? !now.transposed : now.transposed;
  const span = Math.max(h, w, rows.length, rows[0]!.length) + GUIDE_CELLS + 1;
  sheet.getRangeByIndexes(range.r1, range.c1, span, span).clear("All");
  for (let r = range.r1; r < range.r1 + LINE_ORDER.length + 2; r++)
    sheet.getRangeByIndexes(r, 0, 1, 1).format.rowHeight = 15;
  writeGrid({ sheet, r1: range.r1, c1: range.c1, transposed }, rows, lines, formats);
  copy.settle();
  fitColumns(sheet);
  widenCorner(sheet, { transposed, lines });
  const [down, across] = transposed
    ? [rows[0]!.length, rows.length]
    : [rows.length, rows[0]!.length];
  return {
    workbook: copy,
    range: { ...range, r2: range.r1 + down - 1, c2: range.c1 + across - 1 },
  };
}

function seedStackedColumn(sheet: Sheet, s: StackedColumnState): void {
  sheet.name = chartTitle(s);
  const base = s.baseRow || s.columns.some((c) => c.hundred);
  seedSeriesGrid(
    sheet,
    s.columns.map((c) => c.label),
    s.series.map((x, si) => ({
      name: x.name,
      cells: s.columns.map((c) => c.values[si] ?? (blankable(x.type) ? "" : 0)),
    })),
    {
      transposed: s.transposed ?? transposedByDefault("reducto.stackedColumn", s),
      lines: { base: base ? s.columns.map((c) => c.hundred) : undefined },
    },
  );
}

/** A total bar is `e` in each of its cells; the chart computes it. */
function seedWaterfall(sheet: Sheet, s: WaterfallState): void {
  sheet.name = "Waterfall";
  const base = s.baseRow || s.columns.some((c) => c.hundred);
  seedSeriesGrid(
    sheet,
    s.columns.map((c) => c.label),
    s.series.map((x, si) => ({
      name: x.name,
      cells: s.columns.map((c) => (c.kind === "total" ? "e" : (c.values[si] ?? 0))),
    })),
    {
      transposed: s.transposed,
      lines: { base: base ? s.columns.map((c) => c.hundred) : undefined },
    },
  );
}

function seedMekko(sheet: Sheet, s: MekkoState): void {
  sheet.name = "Marimekko";
  const base = s.baseRow || s.columns.some((c) => c.hundred);
  const width = s.widthRow || s.axis === "unit" || s.columns.some((c) => c.width != null);
  seedSeriesGrid(
    sheet,
    s.columns.map((c) => c.label),
    s.series.map((x, si) => ({ name: x.name, cells: s.columns.map((c) => c.values[si] ?? 0) })),
    {
      transposed: s.transposed,
      lines: {
        base: base ? s.columns.map((c) => c.hundred) : undefined,
        width: width ? s.columns.map((c) => c.width) : undefined,
      },
    },
  );
}

function seedGantt(sheet: Sheet, s: GanttState): void {
  sheet.name = "Gantt";
  sheet.getRange("A1:G1").values = [
    ["Workstream", "Task", "Kind", "Start", "End", "Progress", "Owner"],
  ];
  sheet.getRange("A1:G1").format.font.bold = true;
  if (s.rows.length > 0) {
    sheet.getRange(`A2:G${s.rows.length + 1}`).values = s.rows.map((r) => [
      r.workstream,
      r.task,
      r.kind,
      r.start,
      r.end ?? r.start,
      r.progress ?? "",
      r.owner ?? "",
    ]);
    sheet.getRange(`D2:E${s.rows.length + 1}`).numberFormat = s.rows.map(() => [
      "yyyy-mm-dd",
      "yyyy-mm-dd",
    ]);
  }
}

/** A tornado is a bar chart: factors down column A, the left and right series across. */
function seedTornado(sheet: Sheet, s: TornadoState): void {
  sheet.name = "Tornado";
  seedSeriesGrid(
    sheet,
    s.rows.map((r) => r.label),
    [
      { name: s.leftSeries.name, cells: s.rows.map((r) => r.left) },
      { name: s.rightSeries.name, cells: s.rows.map((r) => r.right) },
    ],
    { transposed: s.transposed ?? true },
  );
}

function seedBubble(sheet: Sheet, s: BubbleMatrixState): void {
  sheet.name = "Bubble Matrix";
  sheet.getRange("A1:E1").values = [["Item", "X", "Y", "Size", "Group"]];
  sheet.getRange("A1:E1").format.font.bold = true;
  if (s.points.length > 0) {
    sheet.getRange(`A2:E${s.points.length + 1}`).values = s.points.map((p) => [
      p.label,
      p.x,
      p.y,
      p.size ?? "",
      p.group,
    ]);
  }
}

function seedSankey(sheet: Sheet, s: SankeyState): void {
  sheet.name = "Sankey";
  sheet.getRange("A1:C1").values = [["Source", "Target", "Value"]];
  sheet.getRange("A1:C1").format.font.bold = true;
  if (s.links.length > 0) {
    sheet.getRange(`A2:C${s.links.length + 1}`).values = s.links.map((l) => [
      l.source,
      l.target,
      l.value,
    ]);
  }
}

function seedTable(sheet: Sheet, s: TableState): void {
  sheet.name = "Table";
  const last = colLetter(Math.max(0, s.columns.length - 1));
  sheet.getRange(`A1:${last}1`).values = [s.columns.map((c) => c.header)];
  sheet.getRange(`A1:${last}1`).format.font.bold = true;
  if (s.rows.length > 0) {
    sheet.getRange(`A2:${last}${s.rows.length + 1}`).values = s.rows.map((r) =>
      s.columns.map((_, ci) => r[ci] ?? ""),
    );
  }
}

function seedAgenda(sheet: Sheet, s: AgendaState): void {
  sheet.name = "Agenda";
  sheet.getRange("A1:B1").values = [["Chapter", "Level"]];
  sheet.getRange("A1:B1").format.font.bold = true;
  if (s.chapters.length > 0) {
    sheet.getRange(`A2:B${s.chapters.length + 1}`).values = s.chapters.map((c) => [
      c.title,
      c.level + 1,
    ]);
  }
}

/** One column per group: its label in row 1, one logo name per cell below. */
function seedLogoWall(sheet: Sheet, s: LogoWallState): void {
  sheet.name = "Logo Wall";
  const last = colLetter(Math.max(0, s.groups.length - 1));
  const depth = Math.max(0, ...s.groups.map((g) => g.logos.length));
  sheet.getRange(`A1:${last}1`).values = [s.groups.map((g) => g.label)];
  sheet.getRange(`A1:${last}1`).format.font.bold = true;
  if (depth > 0)
    sheet.getRange(`A2:${last}${depth + 1}`).values = Array.from({ length: depth }, (_, r) => s.groups.map((g) => g.logos[r] ?? ""));
}

function seedProcessFlow(sheet: Sheet, s: ProcessFlowState): void {
  sheet.name = "Process Flow";
  const last = colLetter(s.steps.length);
  sheet.getRange(`A1:${last}1`).values = [["Step", ...s.steps.map((x) => x.label)]];
  sheet.getRange(`A1:${last}1`).format.font.bold = true;
  if (s.rows.length > 0) {
    sheet.getRange(`A2:${last}${s.rows.length + 1}`).values = s.rows.map((r) => [
      r.title,
      ...s.steps.map((_, ci) => r.cells[ci] ?? ""),
    ]);
  }
}

/** A pie is a 100% chart with one category: one slice per row, in sheet order. */
function seedPie(sheet: Sheet, s: PieState): void {
  sheet.name = "Pie";
  seedSeriesGrid(
    sheet,
    [s.title || PIE_CATEGORY],
    [...s.slices].reverse().map((x) => ({ name: x.label, cells: [x.value] })),
    { transposed: s.transposed },
  );
}

const SEEDERS: { [K in ChartKind]: (sheet: Sheet, state: StateOf<K>) => void } = {
  "reducto.stackedColumn": seedStackedColumn,
  "reducto.waterfall": seedWaterfall,
  "reducto.mekko": seedMekko,
  "reducto.gantt": seedGantt,
  "reducto.tornado": seedTornado,
  "reducto.bubble": seedBubble,
  "reducto.sankey": seedSankey,
  "reducto.table": seedTable,
  "reducto.agenda": seedAgenda,
  "reducto.logo-wall": seedLogoWall,
  "reducto.processFlow": seedProcessFlow,
  "reducto.pie": seedPie,
};

export function freshWorkbook(kind: ChartKind, state: AnyChartState): Workbook {
  const excel = ExcelWorkbook.create();
  const sheet = excel.worksheets.getItemAt(0);
  (SEEDERS[kind] as (sheet: Sheet, state: AnyChartState) => void)(sheet, state);
  excel.model.settle();
  fitColumns(sheet);
  if (SERIES_GRID.has(kind)) widenCorner(sheet, gridLayout(excel.model, detectRange(excel.model)));
  return excel.model;
}

/** Best-fit narrows the corner's column; its two names need the width. */
function widenCorner(sheet: Sheet, layout: GridLayout): void {
  const column = sheet.getRangeByIndexes(0, layout.transposed ? layout.lines.length : 0, 1, 1);
  column.format.columnWidth = Math.max(CORNER_MIN_PT, column.format.columnWidth ?? 0);
}

const PIE_CATEGORY = "Share";

/** Charts whose datasheet is a grid of categories and series. */
const SERIES_GRID = new Set<ChartKind>([
  "reducto.stackedColumn",
  "reducto.waterfall",
  "reducto.mekko",
  "reducto.tornado",
  "reducto.pie",
]);

/** A workbook seeded before charts used the grid, which had one category, factor or slice per row. */
export function isOldLayout(kind: ChartKind, wb: Workbook, range: SheetRange): boolean {
  if (!SERIES_GRID.has(kind) || range.sheet >= wb.sheetCount) return false;
  const at = (c: number): unknown => wb.sheet(range.sheet).value(range.r1, range.c1 + c);
  if (kind === "reducto.tornado") return at(0) === "Factor" || at(3) === "Swing";
  if (kind === "reducto.pie") return at(1) === "Value" && at(2) === "Share";
  return at(0) === "Column" || at(0) === "Bar";
}

const MAX_SAVED_ROWS = 1000;
const MAX_SAVED_COLS = 100;

const isBlank = (wb: Workbook, sheet: number, r: number, c: number) => {
  const v: unknown = wb.sheet(sheet).value(r, c);
  return v == null || v === "";
};

/** The chart's block in a new workbook: the first table on the first tab, else the block that starts at A1. */
export function detectRange(wb: Workbook): SheetRange {
  const excel = new ExcelWorkbook(wb);
  const table = excel.worksheets.getItemAt(0).tables.items[0];
  if (table) {
    const t = table.getRange();
    return {
      sheet: 0,
      r1: t.rowIndex,
      c1: t.columnIndex,
      r2: t.rowIndex + t.rowCount - 1,
      c2: t.columnIndex + t.columnCount - 1,
    };
  }
  // A column with a blank header still belongs when the first row under it has a value.
  let c2 = 0;
  while (c2 < MAX_SAVED_COLS && (!isBlank(wb, 0, 0, c2 + 1) || !isBlank(wb, 0, 1, c2 + 1))) c2++;
  let r2 = 0;
  const rowFilled = (r: number) =>
    Array.from({ length: c2 + 1 }, (_, c) => c).some((c) => !isBlank(wb, 0, r, c));
  while (r2 < MAX_SAVED_ROWS && rowFilled(r2 + 1)) r2++;
  return { sheet: 0, r1: 0, c1: 0, r2: Math.max(1, r2), c2 };
}

/** "Sheet1!A1:E6", as Excel's Select Data names the chart data range. */
export function rangeAddress(wb: Workbook, range: SheetRange): string {
  const name = wb.sheetNames()[range.sheet] ?? "";
  const tab = /^[A-Za-z_][\w.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
  return `${tab}!${colLetter(range.c1)}${range.r1 + 1}:${colLetter(range.c2)}${range.r2 + 1}`;
}

/** A 1-based block of written cells, as the grid's edit event reports it. */
export type WrittenBlock = { sheet: number; r1: number; c1: number; r2: number; c2: number };

/**
 * Typing in the row under the block grows it down, and a new header to its right grows it across, as an Excel
 * table does. Other cells stay scratch space.
 */
export function grownRange(
  wb: Workbook,
  range: SheetRange,
  block: WrittenBlock,
): SheetRange | null {
  if (block.sheet !== range.sheet) return null;
  const r0 = block.r1 - 1;
  const r1 = block.r2 - 1;
  const c0 = block.c1 - 1;
  const c1 = block.c2 - 1;
  const filled = (rs: number, re: number, cs: number, ce: number) => {
    for (let r = rs; r <= re; r++)
      for (let c = cs; c <= ce; c++) if (!isBlank(wb, range.sheet, r, c)) return true;
    return false;
  };
  const down = r0 <= range.r2 + 1 && r1 > range.r2 && c0 >= range.c1 && c1 <= range.c2;
  if (down && filled(range.r2 + 1, r1, c0, c1)) return { ...range, r2: r1 };
  const across = r0 === range.r1 && c0 <= range.c2 + 1 && c1 > range.c2;
  if (across && filled(range.r1, range.r1, range.c2 + 1, c1)) return { ...range, c2: c1 };
  return null;
}

export type Problem = { text: string; at?: { sheet: number; r: number; c: number } };
export type SheetResult = { state: AnyChartState | null; problems: Problem[] };

export type DataShape = { columns: string[]; note: string; dropHint?: string };

export const DATA_SHAPES: Record<ChartKind, DataShape> = {
  "reducto.stackedColumn": {
    columns: ["Series", "Category 1", "Category 2…"],
    note: "Categories (e.g. years) along row 1 and one series per row, named in column A. Numbers are 0 or more; totals are worked out. The 100%= button adds a row under the categories; % cells then stand for that share of it. Transpose swaps rows and columns.",
    dropHint: "Row 1: categories · Column A: series",
  },
  "reducto.waterfall": {
    columns: ["Series", "Bar 1", "Bar 2…"],
    note: "Bars along row 1 and one series per row, named in column A. Type e in a bar's cells to make it a total the chart works out. The 100%= row sets what % difference arrows measure against.",
    dropHint: "Row 1: bars · Column A: series · e marks a total",
  },
  "reducto.mekko": {
    columns: ["Series", "Category 1", "Category 2…"],
    note: "Categories along row 1 and one segment per row, named in column A. Numbers are 0 or more; each category's width is its total, or its Width row value.",
    dropHint: "Row 1: categories · Column A: segments",
  },
  "reducto.gantt": {
    columns: ["Workstream", "Task", "Kind", "Start", "End", "Progress", "Owner"],
    note: "Kind is bar, milestone, or summary; Start/End are YYYY-MM-DD; Progress is 0 to 1.",
  },
  "reducto.tornado": {
    columns: ["Factor", "Left series", "Right series"],
    note: "As in bar charts: one factor per row down column A, the left series in column B and the right one in C. The swing is worked out.",
    dropHint: "Column A: factors · Row 1: left, right series",
  },
  "reducto.bubble": {
    columns: ["Item", "X", "Y", "Size", "Group"],
    note: "One row per bubble; Size must be above 0.",
  },
  "reducto.sankey": {
    columns: ["Source", "Target", "Value"],
    note: "One row per flow; Value is above 0 and flows may not loop.",
  },
  "reducto.table": {
    columns: ["Column 1", "Column 2…"],
    note: "Row 1 holds the headers and each row below is a table row. Pick each column's cell type (text, number, Harvey ball, checkbox, bar, bullets, rating or tick) in Annotations. A bullets cell takes one bullet per line (Alt+Enter); a rating cell takes negative, medium-low, neutral, medium-high or positive; a tick cell takes TRUE or FALSE.",
  },
  "reducto.agenda": {
    columns: ["Chapter", "Level"],
    note: "One row per chapter, in order. Level is 1 for a chapter, 2 for a subchapter and 3 below that. Every agenda copy in the deck shares this list.",
  },
  "reducto.logo-wall": {
    columns: ["Group 1", "Group 2…"],
    note: "One column per group: its label in row 1 (leave it empty for a plain wall) and one company name per cell below. A name appears once on the wall.",
  },
  "reducto.processFlow": {
    columns: ["Step", "Step 1", "Step 2…"],
    note: "Row 1 names the steps. Each row below is a row of text boxes; column A holds its title.",
  },
  "reducto.pie": {
    columns: ["Slice", "Value"],
    note: "A pie is a 100% chart with one category: one slice per row, named in column A, in sheet order. Values are 0 or more; shares are worked out.",
    dropHint: "Column A: slices · Column B: values",
  },
};

/** What a grid's columns hold, by chart: the series' word, then the category's. */
const GRID_WORDS: Partial<Record<ChartKind, [string, string]>> = {
  "reducto.stackedColumn": ["Series", "Category"],
  "reducto.waterfall": ["Series", "Bar"],
  "reducto.mekko": ["Segment", "Category"],
  "reducto.tornado": ["Series", "Factor"],
  "reducto.pie": ["Slice", "Category"],
};

/** The sheet's shape for the chart's current layout: a transposed grid reads categories down column A. */
export function dataShape(kind: ChartKind, state: AnyChartState): DataShape {
  const shape = DATA_SHAPES[kind];
  const words = GRID_WORDS[kind];
  if (!words) return shape;
  const flag = (state as { transposed?: boolean }).transposed;
  const transposed = flag ?? transposedByDefault(kind, state);
  if (transposed === (kind === "reducto.tornado")) return shape;
  const [series, category] = words;
  const columns = transposed
    ? [category, `${series} 1`, `${series} 2…`]
    : [series, `${category} 1`, `${category} 2…`];
  return { ...shape, columns, dropHint: undefined };
}

const SERIES_COLORS = ["#1E3A5F", "#2E6F9E", "#7CB4D8", "#CBD5E1", "#64748B", "#94A3B8"];
const MAX_PROBLEMS = 20;

type Cell = { text: string; number: number | null; error: string | null };

/** Reads the chart's block with row and column counted from its top-left cell; transposed, rows are sheet columns. */
class Block {
  readonly rows: number;
  readonly cols: number;
  readonly problems: Problem[] = [];
  readonly wb: Workbook;
  readonly range: SheetRange;
  readonly transposed: boolean;
  constructor(wb: Workbook, range: SheetRange, transposed = false) {
    this.wb = wb;
    this.range = range;
    this.transposed = transposed;
    const down = range.r2 - range.r1 + 1;
    const across = range.c2 - range.c1 + 1;
    [this.rows, this.cols] = transposed ? [across, down] : [down, across];
  }

  /** The sheet row and column of a block cell. */
  at(row: number, col: number): { r: number; c: number } {
    const [dr, dc] = this.transposed ? [col, row] : [row, col];
    return { r: this.range.r1 + dr, c: this.range.c1 + dc };
  }

  cell(row: number, col: number): Cell {
    const { r, c } = this.at(row, col);
    const v: unknown = this.wb.sheet(this.range.sheet).value(r, c);
    if (v == null || v === "") return { text: "", number: null, error: null };
    if (typeof v === "number")
      return { text: String(v), number: Number.isFinite(v) ? v : null, error: null };
    if (typeof v === "boolean") return { text: String(v), number: null, error: null };
    const text = String(
      typeof v === "object" && v && "code" in v ? (v as { code: unknown }).code : v,
    ).trim();
    if (typeof v === "object" || /^#[A-Z0-9/]+[!?]?$/.test(text))
      return { text, number: null, error: text };
    const pct = /^[-+]?\d*\.?\d+\s*%$/.test(text);
    const n = text === "" ? NaN : pct ? Number(text.replace("%", "")) / 100 : Number(text);
    return { text, number: Number.isFinite(n) ? n : null, error: null };
  }

  addr(row: number, col: number): string {
    const { r, c } = this.at(row, col);
    return `${colLetter(c)}${r + 1}`;
  }

  flag(text: string, row?: number, col?: number) {
    const at = row == null ? undefined : { sheet: this.range.sheet, ...this.at(row, col ?? 0) };
    this.problems.push({ text, at });
  }

  rowIsEmpty(row: number, width: number): boolean {
    for (let c = 0; c < Math.min(width, this.cols); c++) if (this.cell(row, c).text) return false;
    return true;
  }

  number(row: number, col: number, min?: number): number {
    const cell = this.cell(row, col);
    const at = this.addr(row, col);
    if (cell.error) this.flag(`${at} shows ${cell.error}`, row, col);
    else if (cell.text && cell.number == null)
      this.flag(`${at}: “${cell.text}” is not a number`, row, col);
    else if (min != null && cell.number != null && cell.number < min)
      this.flag(`${at}: ${cell.number} is below ${min}`, row, col);
    return cell.number ?? 0;
  }

  /** Whether a cell shows a percentage: typed with % or formatted as one. */
  isPercent(row: number, col: number): boolean {
    if (this.cell(row, col).text.endsWith("%")) return true;
    const sheet = this.wb.sheet(this.range.sheet);
    const styles = this.wb.styles();
    const { r, c } = this.at(row, col);
    const xf = sheet.styleAt(r, c);
    return /%/.test(styles.formatCode(styles.numFmtIdOf(xf)).replace(/"[^"]*"|\\./g, ""));
  }

  /** A number, or null for an empty cell: a gap in a line. */
  numberOrBlank(row: number, col: number): number | null {
    const cell = this.cell(row, col);
    return !cell.text && !cell.error && cell.number == null ? null : this.number(row, col);
  }
}

/** Series named by the sheet; a series keeps its colour and style by position. */
function withColors<T extends { name: string; color: string }>(names: string[], prev: T[]): T[] {
  return names.map((name, i) => ({
    ...prev[i]!,
    name,
    color: prev[i]?.color ?? SERIES_COLORS[i % SERIES_COLORS.length]!,
  }));
}

type GridColumn = { label: string; col: number };

type Grid = {
  names: string[];
  categories: GridColumn[];
  /** The block row of series `si`. */
  row: (si: number) => number;
  /** The block row of an optional row, when the sheet has it. */
  line: (l: GridLine) => number | undefined;
  transposed: boolean;
};

/**
 * Reads the grid: the categories along row 1 and the series names down column A, to the first blanks.
 * Optional rows sit between them. `names` runs bottom segment first.
 */
function readGrid(b: Block): Grid {
  const lines: GridLine[] = [];
  for (let r = 1; r < b.rows; r++) {
    const l = lineOf(b.cell(r, 0).text);
    if (!l) break;
    lines.push(l);
  }
  const head = 1 + lines.length;
  const read: string[] = [];
  for (let r = head; r < b.rows && b.cell(r, 0).text; r++) read.push(b.cell(r, 0).text);
  if (read.length === 0) b.flag(`${b.addr(head, 0)} needs a series name`, head, 0);
  // Down the sheet, series run top segment first; transposed, bottom segment first.
  const names = b.transposed ? read : [...read].reverse();
  const row = (si: number) => (b.transposed ? head + si : head - 1 + names.length - si);
  const categories: GridColumn[] = [];
  for (let c = 1; c < b.cols; c++) {
    const label = b.cell(0, c).text;
    const empty = names.every((_, si) => !b.cell(row(si), c).text);
    if (!label && empty) continue;
    if (!label) b.flag(`${b.addr(0, c)}: the category needs a name`, 0, c);
    categories.push({ label, col: c });
  }
  const line = (l: GridLine) => (lines.includes(l) ? 1 + lines.indexOf(l) : undefined);
  return { names, categories, row, line, transposed: b.transposed };
}

/** A category's 100%= value, when the sheet has the row and the cell holds one above 0. */
function hundredOf(b: Block, g: Grid, col: number): number | undefined {
  const at = g.line("base");
  const v = at == null ? null : b.numberOrBlank(at, col);
  return v != null && v > 0 ? v : undefined;
}

/** A % cell in a category with a 100%= value stands for that share of it. */
function scaled(b: Block, row: number, col: number, v: number, hundred: number | undefined) {
  return hundred != null && b.isPercent(row, col) ? v * hundred : v;
}

/** The layout flags a chart keeps, so a fresh sheet comes back the same way round. */
function layoutFlags(g: Grid, transposedByDefault = false) {
  return {
    baseRow: g.line("base") != null || undefined,
    transposed: g.transposed === transposedByDefault ? undefined : g.transposed,
  };
}

function parseStackedColumn(b: Block, p: StackedColumnState): StackedColumnState {
  const g = readGrid(b);
  const columns: StackedColumnState["columns"] = g.categories.map(({ label, col }) => {
    const hundred = hundredOf(b, g, col);
    const values = g.names.map((_, si) => {
      if (blankable(p.series[si]?.type)) return b.numberOrBlank(g.row(si), col);
      return scaled(b, g.row(si), col, b.number(g.row(si), col, 0), hundred);
    });
    return hundred != null ? { label, values, hundred } : { label, values };
  });
  if (columns.length < 1) b.flag("A Stacked Column needs at least 1 category");
  const labels = new Set(columns.map((c) => c.label));
  return {
    ...p,
    ...layoutFlags(g, transposedByDefault("reducto.stackedColumn", p)),
    series: withColors(g.names, p.series),
    columns,
    cagrArrows: p.cagrArrows.filter((a) => labels.has(a.from) && labels.has(a.to)),
    diffArrows: p.diffArrows.filter((a) => labels.has(a.from) && labels.has(a.to)),
    categoryBreaks: p.categoryBreaks?.filter((l) => labels.has(l)),
  };
}

const isTotalMark = (text: string) => text.toLowerCase() === "e";

/** Series whose empty cells stay empty: a gap in a line, no net or table entry. */
const blankable = (type: string | undefined) =>
  type === "line" || type === "net" || type === "table";

/** A step keeps its restart by label, or by position when the sheet renamed bars without adding any. */
function restarts(p: WaterfallState, label: string, at: number, count: number): boolean {
  const prev =
    p.columns.find((c) => c.label === label) ??
    (count === p.columns.length ? p.columns[at] : undefined);
  return prev?.kind === "step" && Boolean(prev.restart);
}

/** A category whose cells read `e` is a total bar. */
function parseWaterfall(b: Block, p: WaterfallState): WaterfallState {
  const g = readGrid(b);
  const columns: WaterfallState["columns"] = g.categories.map(({ label, col }, at) => {
    const hundred = hundredOf(b, g, col);
    const extra = hundred != null ? { hundred } : {};
    const cells = g.names.map((_, si) => b.cell(g.row(si), col).text);
    if (cells.some(isTotalMark)) {
      cells.forEach((t, si) => {
        if (t && !isTotalMark(t))
          b.flag(`${b.addr(g.row(si), col)}: a total bar is e in every row`, g.row(si), col);
      });
      return { label, kind: "total", ...extra };
    }
    const values = g.names.map((_, si) =>
      scaled(b, g.row(si), col, b.number(g.row(si), col), hundred),
    );
    const restart = restarts(p, label, at, g.categories.length) || undefined;
    return { label, kind: "step", values, ...(restart ? { restart } : {}), ...extra };
  });
  if (columns.length < 2) b.flag("A waterfall needs at least 2 bars");
  const labels = new Set(columns.map((c) => c.label));
  return {
    ...p,
    ...layoutFlags(g),
    series: withColors(g.names, p.series),
    columns,
    arrows: p.arrows.filter((a) => labels.has(a.from) && labels.has(a.to)),
    categoryBreaks: p.categoryBreaks?.filter((l) => labels.has(l)),
  };
}

function parseMekko(b: Block, p: MekkoState): MekkoState {
  const g = readGrid(b);
  const widthAt = g.line("width");
  const columns: MekkoState["columns"] = g.categories.map(({ label, col }) => {
    const hundred = hundredOf(b, g, col);
    const values = g.names.map((_, si) =>
      scaled(b, g.row(si), col, b.number(g.row(si), col, 0), hundred),
    );
    if (g.names.length > 0 && values.every((v) => v <= 0))
      b.flag(`${label || b.addr(0, col)}: the category total is 0`, 0, col);
    const width = widthAt == null ? null : b.numberOrBlank(widthAt, col);
    if (width != null && width <= 0)
      b.flag(`${b.addr(widthAt!, col)}: a width is above 0`, widthAt, col);
    return {
      label,
      values,
      ...(width != null && width > 0 ? { width } : {}),
      ...(hundred != null ? { hundred } : {}),
    };
  });
  if (columns.length < 1) b.flag("A Marimekko needs at least 1 category");
  const last = Math.max(0, columns.length - 1);
  const bracket = p.bracket
    ? { ...p.bracket, from: Math.min(p.bracket.from, last), to: Math.min(p.bracket.to, last) }
    : p.bracket;
  return {
    ...p,
    ...layoutFlags(g),
    widthRow: widthAt != null || undefined,
    series: withColors(g.names, p.series),
    columns,
    bracket,
  };
}

const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);

/** A date cell as YYYY-MM-DD; a date typed into the sheet reads back as an Excel serial number. */
function isoDate(cell: Cell): string {
  if (cell.number != null) {
    if (cell.number < 1 || cell.number > 2958465) return "";
    return new Date(EXCEL_EPOCH_MS + Math.round(cell.number) * 86_400_000)
      .toISOString()
      .slice(0, 10);
  }
  const ms = Date.parse(cell.text);
  return Number.isNaN(ms) ? "" : new Date(ms).toISOString().slice(0, 10);
}

const GANTT_KINDS: GanttRowKind[] = ["bar", "milestone", "summary", "arrow", "bracket", "none"];

function parseGantt(b: Block, p: GanttState): GanttState {
  if (b.cols < 4) b.flag("A Gantt reads Workstream, Task, Kind, Start, End, Progress, Owner");
  const rows: GanttState["rows"] = [];
  for (let r = 1; r < b.rows; r++) {
    if (b.rowIsEmpty(r, 7)) continue;
    const workstream = b.cell(r, 0).text;
    const task = b.cell(r, 1).text;
    if (!task) b.flag(`${b.addr(r, 1)}: the row needs a task name`, r, 1);
    const rawKind = b.cell(r, 2).text.toLowerCase();
    const kind = (GANTT_KINDS.includes(rawKind as GanttRowKind) ? rawKind : "bar") as GanttRowKind;
    const start = isoDate(b.cell(r, 3));
    if (!start) b.flag(`${b.addr(r, 3)}: Start must be a YYYY-MM-DD date`, r, 3);
    const end = isoDate(b.cell(r, 4)) || start;
    const progCell = b.cell(r, 5);
    const progress =
      progCell.number != null ? Math.max(0, Math.min(1, progCell.number)) : undefined;
    const owner = b.cell(r, 6).text || undefined;
    const prev = p.rows.find((x) => x.task === task);
    rows.push({ ...prev, workstream, task, kind, start, end, progress, owner });
  }
  if (rows.length < 1) b.flag("A Gantt needs at least 1 row");
  return { ...p, rows };
}

/** The first series extends left and the second right. */
function parseTornado(b: Block, p: TornadoState): TornadoState {
  const g = readGrid(b);
  if (g.names.length !== 2) b.flag("A Tornado reads 2 series: the left one, then the right one");
  const rows: TornadoState["rows"] = g.categories.map(({ label, col }) => ({
    label,
    left: b.number(g.row(0), col),
    right: g.names.length > 1 ? b.number(g.row(1), col) : 0,
  }));
  if (rows.length < 1) b.flag("A Tornado needs at least 1 factor");
  return {
    ...p,
    transposed: layoutFlags(g, true).transposed,
    leftSeries: { ...p.leftSeries, name: g.names[0] ?? p.leftSeries.name },
    rightSeries: { ...p.rightSeries, name: g.names[1] ?? p.rightSeries.name },
    rows,
  };
}

function parseBubble(b: Block, p: BubbleMatrixState): BubbleMatrixState {
  if (b.cols < 4) b.flag("A Bubble Matrix reads Item, X, Y, Size, Group");
  const points: BubbleMatrixState["points"] = [];
  const seenGroups: string[] = [];
  for (let r = 1; r < b.rows; r++) {
    if (b.rowIsEmpty(r, 5)) continue;
    const label = b.cell(r, 0).text;
    if (!label) b.flag(`${b.addr(r, 0)}: the item needs a name`, r, 0);
    const x = b.number(r, 1);
    const y = b.number(r, 2);
    // A scatter ignores size, so its Size cell may stay empty.
    const size = p.kind === "scatter" && !b.cell(r, 3).text ? undefined : b.number(r, 3, 0.0001);
    const group = b.cell(r, 4).text || p.groups[0]?.name || "Default";
    if (!seenGroups.includes(group)) seenGroups.push(group);
    points.push({ label, x, y, ...(size === undefined ? {} : { size }), group });
  }
  if (points.length < 1) b.flag("A Bubble Matrix needs at least 1 point");
  return { ...p, groups: withColors(seenGroups, p.groups), points };
}

function findLoop(links: SankeyState["links"]): string[] | null {
  const next = new Map<string, string[]>();
  for (const l of links) next.set(l.source, [...(next.get(l.source) ?? []), l.target]);
  const state = new Map<string, 1 | 2>();
  const path: string[] = [];
  const visit = (node: string): string[] | null => {
    if (state.get(node) === 2) return null;
    if (state.get(node) === 1) return [...path.slice(path.indexOf(node)), node];
    state.set(node, 1);
    path.push(node);
    for (const t of next.get(node) ?? []) {
      const loop = visit(t);
      if (loop) return loop;
    }
    path.pop();
    state.set(node, 2);
    return null;
  };
  for (const node of next.keys()) {
    const loop = visit(node);
    if (loop) return loop;
  }
  return null;
}

function parseSankey(b: Block, p: SankeyState): SankeyState {
  if (b.cols < 3) b.flag("A Sankey reads 3 columns: Source, Target and Value");
  const links: SankeyState["links"] = [];
  for (let r = 1; r < b.rows; r++) {
    if (b.rowIsEmpty(r, 3)) continue;
    const source = b.cell(r, 0).text;
    const target = b.cell(r, 1).text;
    if (!source) b.flag(`${b.addr(r, 0)}: the flow needs a source`, r, 0);
    if (!target) b.flag(`${b.addr(r, 1)}: the flow needs a target`, r, 1);
    if (source && source === target)
      b.flag(`Row ${b.range.r1 + r + 1}: a flow cannot go to itself`, r, 1);
    const valueCell = b.cell(r, 2);
    if (!valueCell.text) b.flag(`${b.addr(r, 2)}: the flow needs a value`, r, 2);
    const value = b.number(r, 2);
    if (valueCell.number != null && value <= 0)
      b.flag(`${b.addr(r, 2)}: the value must be above 0`, r, 2);
    links.push({ source, target, value });
  }
  if (links.length < 1) b.flag("A Sankey needs at least 1 flow");
  const loop = b.problems.length === 0 ? findLoop(links) : null;
  if (loop) b.flag(`The flows loop: ${loop.join(" → ")}`);
  return { ...p, links };
}

const CELL_KINDS = new Set(["text", "number", "harvey", "check", "bar", "bullets", "rating", "tick", "logos", "auto"]);

function cellValue(cell: Cell): TableValue {
  if (!cell.text) return null;
  if (cell.text === "true" || cell.text === "false") return cell.text === "true";
  return cell.number ?? cell.text;
}

/** A new column's type from its values: one kind throughout, else `auto` when marks mix with other values. */
function inferKind(values: TableValue[], first: boolean): TableColumn["kind"] {
  const filled = values.filter((v) => v != null);
  if (first || filled.length === 0) return "text";
  if (filled.every((v) => typeof v === "number")) return "number";
  if (filled.every(isHarveyGlyph)) return "harvey";
  if (filled.every(isCheckValue)) return "check";
  if (filled.every((v) => ratingOf(v) !== null)) return "rating";
  if (filled.some((v) => typeof v === "string" && v.includes("\n"))) return "bullets";
  return filled.some((v) => isHarveyGlyph(v) || isCheckValue(v)) ? "auto" : "text";
}

function tableColumn(prev: TableColumn[], header: string, ci: number, values: TableValue[]) {
  const same = prev[ci]?.header === header ? prev[ci] : prev.find((c) => c.header === header);
  if (same && CELL_KINDS.has(same.kind)) return { ...same, header };
  return { header, kind: inferKind(values, ci === 0) };
}

function checkTableCell(b: Block, t: TableState, ri: number, ci: number, r: number) {
  const kind = resolveKind(t, ri, ci);
  const v = t.rows[ri]![ci] ?? null;
  const glyph = kind === "harvey" && isHarveyGlyph(v);
  const numeric = kind === "number" || kind === "bar" || kind === "harvey";
  if (numeric && !glyph && v != null && typeof v !== "number")
    b.flag(`${b.addr(r, ci)}: “${v}” is not a number`, r, ci);
  if (kind === "harvey" && typeof v === "number" && (v < 0 || v > 4))
    b.flag(`${b.addr(r, ci)}: a Harvey ball is ○◔◑◕●, 0 to 1, or 0 to 4 quarters`, r, ci);
  if (kind === "rating" && v != null && v !== "" && ratingOf(v) === null)
    b.flag(`${b.addr(r, ci)}: a rating is ${RATINGS.join(", ")}`, r, ci);
}

/** Keeps the cell overrides whose row label and header still exist. */
function liveOverrides(t: TableState): TableState["cellKinds"] {
  if (!t.cellKinds) return undefined;
  const live = new Set(
    t.rows.flatMap((row) => t.columns.map((col) => cellKey(String(row[0] ?? ""), col.header))),
  );
  return Object.fromEntries(Object.entries(t.cellKinds).filter(([k]) => live.has(k)));
}

function parseTable(b: Block, p: TableState): TableState {
  // A column runs to the last one with a header or a value: a header may be blank (row headers, a rating column).
  let width = 0;
  for (let c = 0; c < b.cols; c++)
    for (let r = 0; r < b.rows; r++) if (b.cell(r, c).text) width = c + 1;
  const headers = Array.from({ length: width }, (_, c) => b.cell(0, c).text);
  if (headers.length === 0) b.flag(`${b.addr(0, 0)} needs a column header`, 0, 0);
  const rows: TableValue[][] = [];
  const at: number[] = [];
  for (let r = 1; r < b.rows; r++) {
    if (b.rowIsEmpty(r, headers.length)) continue;
    rows.push(headers.map((_, ci) => cellValue(b.cell(r, ci))));
    at.push(r);
  }
  if (rows.length < 1) b.flag("A table needs at least 1 row");
  const columns = headers.map((h, ci) =>
    tableColumn(
      p.columns,
      h,
      ci,
      rows.map((row) => row[ci] ?? null),
    ),
  );
  const next: TableState = { ...p, columns, rows };
  next.cellKinds = liveOverrides(next);
  rows.forEach((row, ri) => row.forEach((_, ci) => checkTableCell(b, next, ri, ci, at[ri]!)));
  return next;
}

function parseAgenda(b: Block, p: AgendaState): AgendaState {
  const chapters: AgendaState["chapters"] = [];
  const seen = new Set<string>();
  for (let r = 1; r < b.rows; r++) {
    if (b.rowIsEmpty(r, 2)) continue;
    const title = b.cell(r, 0).text;
    if (!title) b.flag(`${b.addr(r, 0)}: the chapter needs a name`, r, 0);
    else if (seen.has(title)) b.flag(`${b.addr(r, 0)}: “${title}” is already a chapter`, r, 0);
    seen.add(title);
    const levelCell = b.cell(r, 1);
    const level = levelCell.text ? b.number(r, 1) : 1;
    if (levelCell.number != null && ![1, 2, 3].includes(level))
      b.flag(`${b.addr(r, 1)}: Level must be 1, 2 or 3`, r, 1);
    const { split, hidden } = p.chapters.find((c) => c.title === title) ?? {};
    chapters.push({
      title,
      level: Math.max(0, Math.min(2, Math.round(level) - 1)),
      ...(split ? { split } : {}),
      ...(hidden ? { hidden } : {}),
    });
  }
  if (chapters.length < 1) b.flag("An agenda needs at least 1 chapter");
  return { ...p, chapters };
}

/** One group per column with a label or a name; highlights follow only names still on the wall. */
function parseLogoWall(b: Block, p: LogoWallState): LogoWallState {
  const groups: LogoWallState["groups"] = [];
  const seen = new Set<string>();
  for (let c = 0; c < b.cols; c++) {
    const logos: string[] = [];
    for (let r = 1; r < b.rows; r++) {
      const name = b.cell(r, c).text;
      if (!name) continue;
      if (seen.has(name)) b.flag(`${b.addr(r, c)}: “${name}” is already on the wall`, r, c);
      seen.add(name);
      logos.push(name);
    }
    const label = b.cell(0, c).text;
    if (label || logos.length) groups.push({ label, logos });
  }
  if (groups.length < 1) b.flag("A logo wall needs at least 1 group");
  return { ...p, groups, highlight: p.highlight.filter((n) => seen.has(n)) };
}

/** Steps keep their colour by position; groups and the current step follow a renamed step. */
function parseProcessFlow(b: Block, p: ProcessFlowState): ProcessFlowState {
  const labels: string[] = [];
  for (let c = 1; c < b.cols && b.cell(0, c).text; c++) labels.push(b.cell(0, c).text);
  if (labels.length < 1) b.flag(`${b.addr(0, 1)} needs a step name`, 0, 1);
  const seen = new Set<string>();
  labels.forEach((l, i) => {
    if (seen.has(l)) b.flag(`${b.addr(0, i + 1)}: “${l}” is already a step`, 0, i + 1);
    seen.add(l);
  });
  const rows: ProcessFlowState["rows"] = [];
  for (let r = 1; r < b.rows; r++) {
    if (b.rowIsEmpty(r, labels.length + 1)) continue;
    rows.push({ title: b.cell(r, 0).text, cells: labels.map((_, ci) => b.cell(r, ci + 1).text) });
  }
  const rename = new Map(p.steps.map((s, i) => [s.label, labels[i] ?? s.label]));
  const retitle = new Map(p.rows.map((r, i) => [r.title, rows[i]?.title ?? r.title]));
  const valid = (l: string) => seen.has(rename.get(l) ?? l);
  const current = p.current && valid(p.current) ? rename.get(p.current)! : null;
  return {
    ...p,
    steps: labels.map((label, i) => ({ ...p.steps[i], label })),
    rows,
    current,
    groups: p.groups
      .filter((g) => valid(g.from) && valid(g.to))
      .map((g) => ({ ...g, from: rename.get(g.from)!, to: rename.get(g.to)! })),
    cells: p.cells
      ?.filter((c) => valid(c.from) && valid(c.to))
      .map((c) => ({
        ...c,
        row: retitle.get(c.row) ?? c.row,
        from: rename.get(c.from)!,
        to: rename.get(c.to)!,
      })),
  };
}

/** Slices keep their colour by position. */
function parsePie(b: Block, p: PieState): PieState {
  const g = readGrid(b);
  const col = g.categories[0]?.col ?? 1;
  if (g.categories.length > 1) b.flag("A Pie reads one category: its slices' values", 0, 2);
  const slices: PieState["slices"] = [...g.names].reverse().map((label, i) => {
    const si = g.names.length - 1 - i;
    return { ...p.slices[i], label, value: b.number(g.row(si), col, 0) };
  });
  if (!slices.some((s) => s.value > 0)) b.flag("A Pie needs at least one slice above 0");
  const at = p.slices.findIndex((s) => s.label === p.pulled);
  return { ...p, slices, pulled: slices[at]?.label };
}

const PARSERS: { [K in ChartKind]: (b: Block, prev: StateOf<K>) => StateOf<K> } = {
  "reducto.stackedColumn": parseStackedColumn,
  "reducto.waterfall": parseWaterfall,
  "reducto.mekko": parseMekko,
  "reducto.gantt": parseGantt,
  "reducto.tornado": parseTornado,
  "reducto.bubble": parseBubble,
  "reducto.sankey": parseSankey,
  "reducto.table": parseTable,
  "reducto.agenda": parseAgenda,
  "reducto.logo-wall": parseLogoWall,
  "reducto.processFlow": parseProcessFlow,
  "reducto.pie": parsePie,
};

/** Recalculates the workbook and reads the chart from its block, or the problems that block it. */
export function workbookToState(
  kind: ChartKind,
  wb: Workbook,
  range: SheetRange,
  prev: AnyChartState,
): SheetResult {
  wb.settle();
  const b = new Block(wb, range, SERIES_GRID.has(kind) && gridLayout(wb, range).transposed);
  if (range.sheet >= wb.sheetCount) {
    b.flag("The data range's tab was deleted");
    return { state: null, problems: b.problems };
  }
  const parse = PARSERS[kind] as (b: Block, prev: AnyChartState) => AnyChartState;
  const state = parse(b, prev);
  return b.problems.length > 0
    ? { state: null, problems: b.problems.slice(0, MAX_PROBLEMS) }
    : { state, problems: [] };
}

/** The chart fields the datasheet writes; the inspector's colours, arrows and units are not among them. */
export function dataKey(kind: ChartKind, s: AnyChartState): string {
  if (kind === "reducto.sankey") return JSON.stringify((s as SankeyState).links);
  if (kind === "reducto.agenda") return JSON.stringify((s as AgendaState).chapters);
  if (kind === "reducto.logo-wall") return JSON.stringify((s as LogoWallState).groups);
  if (kind === "reducto.pie") {
    const pie = s as PieState;
    return JSON.stringify([pie.slices.map((x) => [x.label, x.value]), pie.transposed]);
  }
  if (kind === "reducto.processFlow") {
    const f = s as ProcessFlowState;
    return JSON.stringify([f.steps.map((x) => x.label), f.rows]);
  }
  if (kind === "reducto.table") {
    const t = s as TableState;
    return JSON.stringify([t.columns.map((c) => c.header), t.rows]);
  }
  if (kind === "reducto.gantt") return JSON.stringify((s as GanttState).rows);
  if (kind === "reducto.tornado") {
    const t = s as TornadoState;
    return JSON.stringify([t.leftSeries.name, t.rightSeries.name, t.rows, t.transposed]);
  }
  if (kind === "reducto.bubble") {
    const b = s as BubbleMatrixState;
    return JSON.stringify([b.groups.map((g) => g.name), b.points]);
  }
  const x = s as StackedColumnState | WaterfallState | MekkoState;
  const layout = [x.baseRow, x.transposed, "widthRow" in x ? x.widthRow : undefined];
  return JSON.stringify([x.series.map((v) => v.name), x.columns, layout]);
}

function parseCsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  const delimiter = (text.split("\n", 1)[0] ?? "").includes("\t") ? "\t" : ",";
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') ((field += '"'), i++);
      else if (ch === '"') quoted = false;
      else field += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === delimiter) (row.push(field), (field = ""));
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      (row.push(field), rows.push(row), (row = []), (field = ""));
    } else field += ch;
  }
  if (field || row.length) (row.push(field), rows.push(row));
  return rows.filter((r) => r.some((c) => c.trim()));
}

/** The settings that hold values of the old data: axis breaks and fixed axis ends. Replacing the data drops them. */
const SCALE_KEYS = [
  "valueBreak",
  "yBreak",
  "axisMin",
  "axisMax",
  "secondaryAxisMin",
  "secondaryAxisMax",
  "xMin",
  "xMax",
  "yMin",
  "yMax",
] as const;

/** `state` with its axis break and axis range back to automatic, as after a file replaces its data. */
export function autoScale<S extends object>(state: S): S {
  const next = { ...state } as Record<string, unknown>;
  for (const key of SCALE_KEYS) delete next[key];
  return next as S;
}

/** Reads a dropped `.xlsx` or `.csv` file into a workbook; `detectRange` finds the chart's block in it. */
export async function workbookFromFile(file: File): Promise<Workbook> {
  if (/\.(csv|tsv|txt)$/i.test(file.name)) {
    const rows = parseCsv(await file.text());
    if (rows.length === 0) throw new Error(`${file.name} is empty`);
    const width = Math.max(...rows.map((r) => r.length));
    const excel = ExcelWorkbook.create();
    const sheet = excel.worksheets.getItemAt(0);
    sheet.getRange(`A1:${colLetter(width - 1)}${rows.length}`).values = rows.map((r) =>
      Array.from({ length: width }, (_, c) => {
        const cell = (r[c] ?? "").trim();
        const n = cell === "" ? NaN : Number(cell);
        return Number.isFinite(n) ? n : cell;
      }),
    );
    sheet.getRange(`A1:${colLetter(width - 1)}1`).format.font.bold = true;
    excel.model.settle();
    fitColumns(sheet);
    return excel.model;
  }
  if (!/\.xlsx$/i.test(file.name)) throw new Error("Drop an .xlsx or .csv file");
  const excel = ExcelWorkbook.fromBytes(new Uint8Array(await file.arrayBuffer()));
  excel.model.settle();
  fitIfUnsized(excel.model);
  return excel.model;
}
