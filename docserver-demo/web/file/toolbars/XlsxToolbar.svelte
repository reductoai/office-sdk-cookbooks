<script lang="ts">
  import { ACCOUNTING, COMMA, NUMBER_FORMATS, PERCENT, type XlsxCommand } from "@reductoai/xlsx/editor";
  import type { XlsxEditorModel } from "@reductoai/xlsx-editor";
  import { MenuCheckboxItem, MenuItem, MenuItemIcon, MenuItemIndicator, MenuSeparator } from "@ui-sdk/svelte/menu";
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
  } from "@lucide/svelte";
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
    valueIn,
  } from "../../ui/dock/index.ts";
  import CommaIcon from "./CommaIcon.svelte";

  type Of<T extends XlsxCommand["type"]> = Extract<XlsxCommand, { type: T }>;
  type AutoFitMode = "cols" | "rows" | "both";

  let { model, ...place }: BarPlace & { model: XlsxEditorModel | null } = $props();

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

  const state = $derived.by(() => {
    const f = model?.format;
    return {
      bold: Boolean(f?.bold),
      italic: Boolean(f?.italic),
      underline: (f?.underline ?? "None") !== "None",
      strike: Boolean(f?.strike),
      size: f?.size ?? null,
      color: f?.color ?? "#000000",
      fill: f?.fill ?? null,
      horizontal: f?.horizontal ?? "General",
      wrap: Boolean(f?.wrap),
      merged: Boolean(f?.merged),
      category: f?.category ?? "General",
      off: !model?.view || model.readOnly,
      canUndo: Boolean(model?.canUndo),
      canRedo: Boolean(model?.canRedo),
      filtered: Boolean(model?.filtered),
      gridlines: model?.gridlines ?? true,
    };
  });

  const focusGrid = (): void => {
    requestAnimationFrame(() => model?.view?.canvas.focus({ preventScroll: true }));
  };

  function run(command: XlsxCommand): void {
    model?.run(command);
    focusGrid();
  }

  function autofit(mode: AutoFitMode): void {
    const edits = model?.view?.edits;
    const sel = model?.selection;
    if (!model || !edits || !sel) return;
    const grid = model;
    void grid
      .external(async () => {
        const ws = edits.excel.worksheets.getItem(edits.workbook.sheet(sel.sheet).name);
        for (const area of sel.areas ?? [sel]) {
          if (mode !== "rows") ws.getRangeByIndexes(0, area.c1 - 1, 1_048_576, area.c2 - area.c1 + 1).format.autofitColumns();
          if (mode !== "cols") ws.getRangeByIndexes(area.r1 - 1, 0, area.r2 - area.r1 + 1, 1).format.autofitRows();
        }
      })
      .catch((err: unknown) => {
        grid.error = err instanceof Error ? err.message : String(err);
      })
      .finally(focusGrid);
  }

  const cells = (value: string): void => {
    const command = CELLS[value];
    if (command) run(command);
  };
</script>

<DockFrame {...place} label="Format" disabled={state.off}>
  <Section label="History">
    <Action icon={Undo2} label="Undo" onClick={() => run({ type: "undo" })} disabled={!state.canUndo} />
    <Action icon={Redo2} label="Redo" onClick={() => run({ type: "redo" })} disabled={!state.canRedo} />
  </Section>
  <Divider />
  <Section label="Font">
    {#if !place.labels && place.dock !== "top"}
      <Action icon={AArrowUp} label="Increase font size" onClick={() => run({ type: "growFont", step: 1 })} />
      <Action icon={AArrowDown} label="Decrease font size" onClick={() => run({ type: "growFont", step: -1 })} />
    {:else}
      <SizeField value={state.size} onCommit={(size) => run({ type: "font", font: { size } })} />
    {/if}
    {#each MARKS as { mark, label, icon } (mark)}
      <Switch {icon} {label} pressed={state[mark]} onPress={() => run({ type: "toggle", mark })} />
    {/each}
    <ColorDrop icon={Baseline} label="Font color" swatch={state.color} onPick={(color) => run({ type: "font", font: { color } })} />
    <ColorDrop
      icon={PaintBucket}
      label="Fill color"
      swatch={state.fill}
      none="No fill"
      onPick={(color) => run({ type: "fill", color: color === "none" ? null : color })}
    />
  </Section>
  <Divider />
  <Section label="Alignment">
    <Segment
      label="Horizontal alignment"
      items={ALIGNS}
      value={state.horizontal}
      onChange={(horizontal) => run({ type: "align", horizontal: horizontal ?? "General" })}
    />
    <Switch icon={WrapText} label="Wrap text" pressed={state.wrap} onPress={(on) => run({ type: "wrap", on })} />
    <Switch
      icon={TableCellsMerge}
      label="Merge & center"
      pressed={state.merged}
      onPress={(on) => run({ type: "merge", how: on ? "center" : "unmerge" })}
    />
  </Section>
  <Divider />
  <Section label="Number">
    <Picker
      icon={Hash}
      label="Number format"
      value={state.category}
      options={NUMBER_OPTIONS}
      onPick={(category) => {
        const found = NUMBER_FORMATS.find((n) => n.category === category);
        if (found) run({ type: "numberFormat", code: found.code });
      }}
    />
    <Action icon={DollarSign} label="Accounting" onClick={() => run({ type: "numberFormat", code: ACCOUNTING })} />
    <Action icon={Percent} label="Percent style" onClick={() => run({ type: "numberFormat", code: PERCENT })} />
    <Action icon={CommaIcon} label="Comma style" onClick={() => run({ type: "numberFormat", code: COMMA })} />
    <Action icon={DecimalsArrowRight} label="More decimals" onClick={() => run({ type: "decimals", step: 1 })} />
    <Action icon={DecimalsArrowLeft} label="Fewer decimals" onClick={() => run({ type: "decimals", step: -1 })} />
  </Section>
  <Divider />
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
      {#each BORDERS as { value, label } (value)}
        <MenuItem class="menu-item" {value}>{label}</MenuItem>
      {/each}
    </Drop>
    <Drop icon={Rows3} label="Rows and columns" onAction={cells}>
      <MenuItem class="menu-item" value="insert-rows">Insert rows</MenuItem>
      <MenuItem class="menu-item" value="insert-cols">Insert columns</MenuItem>
      <MenuSeparator class="menu-sep" />
      <MenuItem class="menu-item" value="delete-rows" destructive>Delete rows</MenuItem>
      <MenuItem class="menu-item" value="delete-cols" destructive>Delete columns</MenuItem>
    </Drop>
    <Drop
      icon={Scaling}
      label="AutoFit"
      onAction={(value) => {
        const mode = valueIn(AUTOFIT, value);
        if (mode) autofit(mode);
      }}
    >
      {#each AUTOFIT as { value, label, icon: Icon } (value)}
        <MenuItem class="menu-item" {value}>
          <MenuItemIcon class="menu-icon"><Icon /></MenuItemIcon>
          {label}
        </MenuItem>
      {/each}
    </Drop>
    <Drop icon={Eraser} label="Clear" onAction={cells}>
      <MenuItem class="menu-item" value="clear-all">Clear all</MenuItem>
      <MenuItem class="menu-item" value="clear-formats">Clear formats</MenuItem>
      <MenuItem class="menu-item" value="clear-contents">Clear contents</MenuItem>
    </Drop>
    <Drop
      icon={ArrowDownAZ}
      label="Sort"
      onAction={(value) => {
        const order = valueIn(SORTS, value);
        if (order) run({ type: "sort", order });
      }}
    >
      {#each SORTS as { value, label, icon: Icon } (value)}
        <MenuItem class="menu-item" {value}>
          <MenuItemIcon class="menu-icon"><Icon /></MenuItemIcon>
          {label}
        </MenuItem>
      {/each}
    </Drop>
    <Switch icon={Funnel} label="Filter" pressed={state.filtered} onPress={() => run({ type: "filter" })} />
    <Drop
      icon={Eye}
      label="View"
      onAction={(value) => {
        const how = valueIn(FREEZES, value);
        if (how) run({ type: "freeze", how });
      }}
    >
      {#each FREEZES as { value, label } (value)}
        <MenuItem class="menu-item" {value}>
          <MenuItemIcon class="menu-icon"><Snowflake /></MenuItemIcon>
          {label}
        </MenuItem>
      {/each}
      <MenuSeparator class="menu-sep" />
      <MenuCheckboxItem
        class="menu-item"
        value="gridlines"
        checked={state.gridlines}
        onCheckedChange={(show) => run({ type: "gridlines", show })}
      >
        <MenuItemIcon class="menu-icon"><Grid3x3 /></MenuItemIcon>
        <span class="menu-text">Gridlines</span>
        <MenuItemIndicator class="menu-check"><Check aria-hidden="true" /></MenuItemIndicator>
      </MenuCheckboxItem>
    </Drop>
  </Section>
</DockFrame>
