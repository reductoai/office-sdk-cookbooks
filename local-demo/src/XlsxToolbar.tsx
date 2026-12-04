import type { SVGProps } from "react";
import {
  ACCOUNTING,
  COMMA,
  NUMBER_FORMATS,
  PERCENT,
  type XlsxCommand,
} from "@reductoai/xlsx/editor";
import type { XlsxEditorModel } from "@reductoai/xlsx-editor";
import { useXlsxEditor } from "@reductoai/xlsx-editor/react";
import {
  MenuCheckboxItem,
  MenuItem,
  MenuItemIcon,
  MenuItemIndicator,
  MenuSeparator,
} from "@ui-sdk/react/menu";
import {
  AArrowDown,
  AArrowUp,
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowUpZA,
  Baseline,
  Bold,
  Check,
  DecimalsArrowLeft,
  DecimalsArrowRight,
  DollarSign,
  Eraser,
  Eye,
  Funnel,
  Grid3x3,
  Hash,
  Italic,
  PaintBucket,
  Percent,
  Redo2,
  Rows3,
  Scaling,
  Sigma,
  Snowflake,
  SquareDashed,
  Strikethrough,
  TableCellsMerge,
  Underline,
  Undo2,
  UnfoldHorizontal,
  UnfoldVertical,
  WrapText,
} from "lucide-react";
import {
  Action,
  type BarPlace,
  ColorDrop,
  Divider,
  DockFrame,
  Drop,
  type LucideIcon,
  Picker,
  Section,
  Segment,
  SizeField,
  Switch,
  useBar,
  valueIn,
} from "./dock-kit.tsx";

type Of<T extends XlsxCommand["type"]> = Extract<XlsxCommand, { type: T }>;
type AutoFitMode = "cols" | "rows" | "both";
type Run = (command: XlsxCommand) => void;

function CommaIcon(props: SVGProps<SVGSVGElement>) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={2}
      strokeLinecap="round"
      {...props}
    >
      <path d="M5 6h14" />
      <path d="M11 14a1.5 1.5 0 1 1 1.5 1.5c0 1.8-.8 3.3-2.5 4.5" />
    </svg>
  );
}

const BORDERS: readonly { value: Of<"borders">["preset"]; label: string }[] = [
  { value: "bottom", label: "Bottom border" },
  { value: "top", label: "Top border" },
  { value: "left", label: "Left border" },
  { value: "right", label: "Right border" },
  { value: "all", label: "All borders" },
  { value: "outside", label: "Outside borders" },
  { value: "thickOutside", label: "Thick box border" },
  { value: "none", label: "No border" },
];

const CELLS: Record<string, XlsxCommand> = {
  "insert-rows": { type: "insert", shift: "rows" },
  "insert-cols": { type: "insert", shift: "cols" },
  "delete-rows": { type: "delete", shift: "rows" },
  "delete-cols": { type: "delete", shift: "cols" },
  "clear-all": { type: "clear", what: "all" },
  "clear-formats": { type: "clear", what: "formats" },
  "clear-contents": { type: "clear", what: "contents" },
};

const AUTOFIT: readonly { value: AutoFitMode; label: string; icon: LucideIcon }[] = [
  { value: "cols", label: "AutoFit column width", icon: UnfoldHorizontal },
  { value: "rows", label: "AutoFit row height", icon: UnfoldVertical },
  { value: "both", label: "AutoFit width & height", icon: Scaling },
];

const SORTS: readonly { value: Of<"sort">["order"]; label: string; icon: LucideIcon }[] = [
  { value: "ascending", label: "Sort A to Z", icon: ArrowDownAZ },
  { value: "descending", label: "Sort Z to A", icon: ArrowUpZA },
];

const FREEZES: readonly { value: Of<"freeze">["how"]; label: string }[] = [
  { value: "panes", label: "Freeze panes" },
  { value: "topRow", label: "Freeze top row" },
  { value: "firstColumn", label: "Freeze first column" },
  { value: "unfreeze", label: "Unfreeze panes" },
];

const ALIGNS = [
  { value: "Left", label: "Align left", icon: AlignLeft },
  { value: "Center", label: "Center", icon: AlignCenter },
  { value: "Right", label: "Align right", icon: AlignRight },
] as const;

const MARKS = [
  { mark: "bold", label: "Bold", icon: Bold },
  { mark: "italic", label: "Italic", icon: Italic },
  { mark: "underline", label: "Underline", icon: Underline },
  { mark: "strike", label: "Strikethrough", icon: Strikethrough },
] as const;

const NUMBER_OPTIONS = NUMBER_FORMATS.map(({ category }) => ({ value: category, label: category }));

const BLANK = {
  bold: false,
  italic: false,
  underline: "None",
  strike: false,
  size: null as number | null,
  color: "#000000",
  fill: null as string | null,
  horizontal: "General",
  wrap: false,
  merged: false,
  category: "General",
};

function readState(m: XlsxEditorModel | null) {
  const f = m?.format ?? BLANK;
  return {
    bold: f.bold,
    italic: f.italic,
    underline: f.underline !== "None",
    strike: f.strike,
    size: f.size,
    color: f.color,
    fill: f.fill,
    horizontal: f.horizontal,
    wrap: f.wrap,
    merged: f.merged,
    category: f.category,
    ...(m
      ? {
          off: !m.view || m.readOnly,
          canUndo: m.canUndo,
          canRedo: m.canRedo,
          filtered: m.filtered,
          gridlines: m.gridlines,
        }
      : IDLE),
  };
}

const IDLE = { off: true, canUndo: false, canRedo: false, filtered: false, gridlines: true };

type State = ReturnType<typeof readState>;

export function XlsxToolbar({ model, ...place }: BarPlace & { model: XlsxEditorModel | null }) {
  const state = useXlsxEditor(model, readState);

  const run: Run = (command) => {
    model?.run(command);
    requestAnimationFrame(() => model?.view?.canvas.focus({ preventScroll: true }));
  };

  const autofit = (mode: AutoFitMode): void => {
    const edits = model?.view?.edits;
    const sel = model?.selection;
    if (!model || !edits || !sel) return;
    void model
      .external(async () => {
        const ws = edits.excel.worksheets.getItem(edits.workbook.sheet(sel.sheet).name);
        for (const area of sel.areas ?? [sel]) {
          if (mode !== "rows") {
            ws.getRangeByIndexes(
              0,
              area.c1 - 1,
              1_048_576,
              area.c2 - area.c1 + 1,
            ).format.autofitColumns();
          }
          if (mode !== "cols") {
            ws.getRangeByIndexes(area.r1 - 1, 0, area.r2 - area.r1 + 1, 1).format.autofitRows();
          }
        }
      })
      .catch((err) => {
        model.error = err instanceof Error ? err.message : String(err);
      })
      .finally(() => {
        requestAnimationFrame(() => model.view?.canvas.focus({ preventScroll: true }));
      });
  };

  return (
    <DockFrame {...place} label="Format" disabled={state.off}>
      <Section label="History">
        <Action
          icon={Undo2}
          label="Undo"
          onClick={() => run({ type: "undo" })}
          disabled={!state.canUndo}
        />
        <Action
          icon={Redo2}
          label="Redo"
          onClick={() => run({ type: "redo" })}
          disabled={!state.canRedo}
        />
      </Section>
      <Divider />
      <FontGroup state={state} run={run} />
      <Divider />
      <Section label="Alignment">
        <Segment
          label="Horizontal alignment"
          items={ALIGNS}
          value={state.horizontal}
          onChange={(horizontal) => run({ type: "align", horizontal: horizontal ?? "General" })}
        />
        <Switch
          icon={WrapText}
          label="Wrap text"
          pressed={state.wrap}
          onPress={(on) => run({ type: "wrap", on })}
        />
        <Switch
          icon={TableCellsMerge}
          label="Merge & center"
          pressed={state.merged}
          onPress={(on) => run({ type: "merge", how: on ? "center" : "unmerge" })}
        />
      </Section>
      <Divider />
      <NumberGroup state={state} run={run} />
      <Divider />
      <CellsGroup state={state} run={run} autofit={autofit} />
    </DockFrame>
  );
}

function FontGroup({ state, run }: { state: State; run: Run }) {
  const { compact } = useBar();
  return (
    <Section label="Font">
      {compact ? (
        <>
          <Action
            icon={AArrowUp}
            label="Increase font size"
            onClick={() => run({ type: "growFont", step: 1 })}
          />
          <Action
            icon={AArrowDown}
            label="Decrease font size"
            onClick={() => run({ type: "growFont", step: -1 })}
          />
        </>
      ) : (
        <SizeField value={state.size} onCommit={(size) => run({ type: "font", font: { size } })} />
      )}
      {MARKS.map(({ mark, label, icon }) => (
        <Switch
          key={mark}
          icon={icon}
          label={label}
          pressed={state[mark]}
          onPress={() => run({ type: "toggle", mark })}
        />
      ))}
      <ColorDrop
        icon={Baseline}
        label="Font color"
        swatch={state.color}
        onPick={(color) => run({ type: "font", font: { color } })}
      />
      <ColorDrop
        icon={PaintBucket}
        label="Fill color"
        swatch={state.fill}
        none="No fill"
        onPick={(color) => run({ type: "fill", color: color === "none" ? null : color })}
      />
    </Section>
  );
}

function NumberGroup({ state, run }: { state: State; run: Run }) {
  return (
    <Section label="Number">
      <Picker
        icon={Hash}
        label="Number format"
        value={state.category}
        options={NUMBER_OPTIONS}
        onPick={(category) => {
          const format = NUMBER_FORMATS.find((n) => n.category === category);
          if (format) run({ type: "numberFormat", code: format.code });
        }}
      />
      <Action
        icon={DollarSign}
        label="Accounting"
        onClick={() => run({ type: "numberFormat", code: ACCOUNTING })}
      />
      <Action
        icon={Percent}
        label="Percent style"
        onClick={() => run({ type: "numberFormat", code: PERCENT })}
      />
      <Action
        icon={CommaIcon}
        label="Comma style"
        onClick={() => run({ type: "numberFormat", code: COMMA })}
      />
      <Action
        icon={DecimalsArrowRight}
        label="More decimals"
        onClick={() => run({ type: "decimals", step: 1 })}
      />
      <Action
        icon={DecimalsArrowLeft}
        label="Fewer decimals"
        onClick={() => run({ type: "decimals", step: -1 })}
      />
    </Section>
  );
}

function CellsGroup({
  state,
  run,
  autofit,
}: {
  state: State;
  run: Run;
  autofit: (mode: AutoFitMode) => void;
}) {
  const cells = (value: string): void => {
    const command = CELLS[value];
    if (command) run(command);
  };
  return (
    <Section label="Cells">
      <Action icon={Sigma} label="AutoSum" onClick={() => run({ type: "autoSum" })} />
      <Drop
        icon={SquareDashed}
        label="Borders"
        onAction={(value) => {
          const preset = valueIn(BORDERS, value);
          if (preset) run({ type: "borders", preset });
        }}
      >
        {BORDERS.map(({ value, label }) => (
          <MenuItem key={value} className="menu-item" value={value}>
            {label}
          </MenuItem>
        ))}
      </Drop>
      <Drop icon={Rows3} label="Rows and columns" onAction={cells}>
        <MenuItem className="menu-item" value="insert-rows">
          Insert rows
        </MenuItem>
        <MenuItem className="menu-item" value="insert-cols">
          Insert columns
        </MenuItem>
        <MenuSeparator className="menu-sep" />
        <MenuItem className="menu-item" value="delete-rows" destructive>
          Delete rows
        </MenuItem>
        <MenuItem className="menu-item" value="delete-cols" destructive>
          Delete columns
        </MenuItem>
      </Drop>
      <Drop
        icon={Scaling}
        label="AutoFit"
        onAction={(value) => {
          const mode = valueIn(AUTOFIT, value);
          if (mode) autofit(mode);
        }}
      >
        {AUTOFIT.map(({ value, label, icon: Icon }) => (
          <MenuItem key={value} className="menu-item" value={value}>
            <MenuItemIcon className="menu-icon">
              <Icon />
            </MenuItemIcon>
            {label}
          </MenuItem>
        ))}
      </Drop>
      <Drop icon={Eraser} label="Clear" onAction={cells}>
        <MenuItem className="menu-item" value="clear-all">
          Clear all
        </MenuItem>
        <MenuItem className="menu-item" value="clear-formats">
          Clear formats
        </MenuItem>
        <MenuItem className="menu-item" value="clear-contents">
          Clear contents
        </MenuItem>
      </Drop>
      <Drop
        icon={ArrowDownAZ}
        label="Sort"
        onAction={(value) => {
          const order = valueIn(SORTS, value);
          if (order) run({ type: "sort", order });
        }}
      >
        {SORTS.map(({ value, label, icon: Icon }) => (
          <MenuItem key={value} className="menu-item" value={value}>
            <MenuItemIcon className="menu-icon">
              <Icon />
            </MenuItemIcon>
            {label}
          </MenuItem>
        ))}
      </Drop>
      <Switch
        icon={Funnel}
        label="Filter"
        pressed={state.filtered}
        onPress={() => run({ type: "filter" })}
      />
      <Drop
        icon={Eye}
        label="View"
        onAction={(value) => {
          const how = valueIn(FREEZES, value);
          if (how) run({ type: "freeze", how });
        }}
      >
        {FREEZES.map(({ value, label }) => (
          <MenuItem key={value} className="menu-item" value={value}>
            <MenuItemIcon className="menu-icon">
              <Snowflake />
            </MenuItemIcon>
            {label}
          </MenuItem>
        ))}
        <MenuSeparator className="menu-sep" />
        <MenuCheckboxItem
          className="menu-item"
          value="gridlines"
          checked={state.gridlines}
          onCheckedChange={(show) => run({ type: "gridlines", show })}
        >
          <MenuItemIcon className="menu-icon">
            <Grid3x3 />
          </MenuItemIcon>
          <span className="menu-text">Gridlines</span>
          <MenuItemIndicator className="menu-check">
            <Check aria-hidden="true" />
          </MenuItemIndicator>
        </MenuCheckboxItem>
      </Drop>
    </Section>
  );
}
