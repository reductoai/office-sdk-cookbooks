<script lang="ts">
  import type { EditorCommand, FormatState } from "@reductoai/docx/editor";
  import { type EditorModel, fontChoices } from "@reductoai/docx-editor";
  import { MenuItem } from "@ui-sdk/svelte/menu";
  import {
    AArrowDown,
    AArrowUp,
    AlignCenter,
    AlignJustify,
    AlignLeft,
    AlignRight,
    Baseline,
    Bold,
    CircleCheck,
    CircleX,
    Eye,
    FilePenLine,
    Highlighter,
    IndentDecrease,
    IndentIncrease,
    Italic,
    List,
    ListOrdered,
    MessageSquarePlus,
    MessagesSquare,
    PanelRight,
    Pilcrow,
    Redo2,
    RemoveFormatting,
    SeparatorHorizontal,
    Strikethrough,
    Table,
    Type,
    Underline,
    Undo2,
  } from "@lucide/svelte";
  import {
    Action,
    type BarPlace,
    ColorDrop,
    Divider,
    DockFrame,
    Drop,
    Picker,
    Section,
    Segment,
    SizeField,
    Switch,
  } from "../../ui/dock/index.ts";

  type Markup = EditorModel["markup"];
  type Balloons = EditorModel["review"]["balloons"];
  type RunFormat = Extract<EditorCommand, { kind: "runFormat" }>["format"];

  let { model, ...place }: BarPlace & { model: EditorModel | null } = $props();

  const ALIGNS = [
    { value: "left", label: "Align left", icon: AlignLeft },
    { value: "center", label: "Center", icon: AlignCenter },
    { value: "right", label: "Align right", icon: AlignRight },
    { value: "justify", label: "Justify", icon: AlignJustify },
  ] as const;

  const MARKS = [
    { mark: "bold", label: "Bold", icon: Bold },
    { mark: "italic", label: "Italic", icon: Italic },
    { mark: "underline", label: "Underline", icon: Underline },
    { mark: "strike", label: "Strikethrough", icon: Strikethrough },
  ] as const;

  const HIGHLIGHTS = [
    { value: "yellow", hex: "#FFFF00", label: "Yellow" },
    { value: "green", hex: "#00FF00", label: "Bright green" },
    { value: "cyan", hex: "#00FFFF", label: "Turquoise" },
    { value: "magenta", hex: "#FF00FF", label: "Pink" },
    { value: "blue", hex: "#0000FF", label: "Blue" },
    { value: "red", hex: "#FF0000", label: "Red" },
    { value: "darkBlue", hex: "#000080", label: "Dark blue" },
    { value: "darkCyan", hex: "#008080", label: "Teal" },
    { value: "darkGreen", hex: "#008000", label: "Green" },
    { value: "darkMagenta", hex: "#800080", label: "Violet" },
    { value: "darkRed", hex: "#800000", label: "Dark red" },
    { value: "darkYellow", hex: "#808000", label: "Dark yellow" },
    { value: "darkGray", hex: "#808080", label: "Gray 50%" },
    { value: "lightGray", hex: "#C0C0C0", label: "Gray 25%" },
    { value: "black", hex: "#000000", label: "Black" },
    { value: "white", hex: "#FFFFFF", label: "White" },
  ] as const;

  const QUICK_STYLES = ["Normal", "Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3", "Quote"];

  const MARKUPS: { value: Markup; label: string }[] = [
    { value: "simple", label: "Simple Markup" },
    { value: "all", label: "All Markup" },
    { value: "none", label: "No Markup" },
    { value: "original", label: "Original" },
  ];

  const BALLOONS: { value: Balloons; label: string }[] = [
    { value: "revisions", label: "Show revisions in balloons" },
    { value: "commentsAndFormatting", label: "Show only comments and formatting in balloons" },
    { value: "inline", label: "Show all revisions inline" },
  ];

  const TABLES = ["2x2", "3x3", "4x4", "3x5", "5x5"];

  const fontOptions = (current: string) =>
    fontChoices(current || undefined).map((name) => ({
      value: name,
      label: name,
      style: `font-family: "${name}", var(--font)`,
    }));

  function readFormat(f: FormatState | null | undefined) {
    return {
      bold: Boolean(f?.bold),
      italic: Boolean(f?.italic),
      underline: Boolean(f?.underline),
      strike: Boolean(f?.strike),
      font: f?.font ?? "",
      size: f?.sizePt ?? null,
      color: f?.color ? `#${f.color}` : "#000000",
      highlight: HIGHLIGHTS.find((h) => h.value === f?.highlight)?.hex ?? null,
      align: f?.alignment ?? null,
      style: f?.paragraph?.styleId ?? "",
    };
  }

  const state = $derived({
    ...readFormat(model?.format),
    off: !model || !model.ir || model.readOnly || model.opening || model.previewing,
    canUndo: Boolean(model?.canUndo),
    canRedo: Boolean(model?.canRedo),
    suggesting: Boolean(model?.suggesting),
    canTrack: model?.suggestingPolicy === "allow",
    markup: model?.markup ?? "all",
  });

  const review = $derived({
    open: Boolean(model?.review.open),
    changes: model?.review.revisions.length ?? 0,
    balloons: model?.review.balloons ?? "revisions",
  });

  /** The paragraph styles Word's Home tab shows first, as the document defines them. */
  const styles = $derived.by(() => {
    if (state.off) return [];
    const all = model?.host?.paragraphStyles() ?? [];
    const quick = QUICK_STYLES.flatMap((name) => all.filter((s) => s.name.toLowerCase() === name.toLowerCase()));
    return (quick.length ? quick : all.filter((s) => s.inUse)).map((s) => ({
      value: s.id,
      label: s.name.replace(/^\w/, (c) => c.toUpperCase()),
    }));
  });

  function run(command: EditorCommand): void {
    if (!model) return;
    void model.run(command);
    requestAnimationFrame(() => model?.focusInput());
  }

  const format = (f: RunFormat): void => run({ kind: "runFormat", format: f });

  const scoped = (pick: (scope: "selection" | "all") => void) => (value: string) => {
    pick(value === "all" ? "all" : "selection");
    requestAnimationFrame(() => model?.focusInput());
  };
</script>

{#snippet fontSize(compact: boolean)}
  {#if compact}
    <Action icon={AArrowUp} label="Increase font size" onClick={() => format({ resizeFont: 1 })} />
    <Action icon={AArrowDown} label="Decrease font size" onClick={() => format({ resizeFont: -1 })} />
  {:else}
    <SizeField value={state.size} onCommit={(sizePt) => format({ sizePt })} />
  {/if}
{/snippet}

<DockFrame {...place} label="Format" disabled={state.off}>
  <Section label="History">
    <Action icon={Undo2} label="Undo" onClick={() => run({ kind: "undo" })} disabled={!state.canUndo} />
    <Action icon={Redo2} label="Redo" onClick={() => run({ kind: "redo" })} disabled={!state.canRedo} />
  </Section>
  <Divider />
  <Section label="Styles">
    <Picker
      icon={Pilcrow}
      label="Style"
      value={state.style}
      options={styles}
      onPick={(styleId) => run({ kind: "paragraphFormat", format: { styleId } })}
    />
  </Section>
  <Divider />
  <Section label="Font">
    <Picker icon={Type} label="Font" value={state.font} options={fontOptions(state.font)} onPick={(font) => format({ font })} />
    {@render fontSize(!place.labels && place.dock !== "top")}
    {#each MARKS as { mark, label, icon } (mark)}
      <Switch {icon} {label} pressed={state[mark]} onPress={(on) => format({ [mark]: on })} />
    {/each}
    <ColorDrop
      icon={Baseline}
      label="Font color"
      swatch={state.color}
      none="Automatic"
      onPick={(color) => format({ color: color === "none" ? null : color.slice(1) })}
    />
    <ColorDrop
      icon={Highlighter}
      label="Highlight"
      swatch={state.highlight}
      swatches={HIGHLIGHTS}
      none="No color"
      onPick={(value) => format({ highlight: value === "none" ? null : (value as RunFormat["highlight"]) })}
    />
    <Action icon={RemoveFormatting} label="Clear formatting" onClick={() => format({ reset: true })} />
  </Section>
  <Divider />
  <Section label="Paragraph">
    <Segment
      label="Alignment"
      items={ALIGNS}
      value={state.align}
      onChange={(alignment) => alignment && run({ kind: "paragraphFormat", format: { alignment } })}
    />
    <Action icon={List} label="Bullets" onClick={() => run({ kind: "list", format: "bullet" })} />
    <Action icon={ListOrdered} label="Numbering" onClick={() => run({ kind: "list", format: "decimal" })} />
    <Action icon={IndentDecrease} label="Decrease indent" onClick={() => run({ kind: "indent", delta: -1 })} />
    <Action icon={IndentIncrease} label="Increase indent" onClick={() => run({ kind: "indent", delta: 1 })} />
  </Section>
  <Divider />
  <Section label="Insert">
    <Drop
      icon={Table}
      label="Table"
      onAction={(value) => {
        const [rows, cols] = value.split("x").map(Number);
        if (rows && cols) run({ kind: "insertTable", rows, cols });
      }}
    >
      {#each TABLES as size (size)}
        <MenuItem class="menu-item" value={size}>{size.replace("x", " × ")} table</MenuItem>
      {/each}
    </Drop>
    <Action icon={SeparatorHorizontal} label="Page break" onClick={() => run({ kind: "insertBreak", break: "page" })} />
  </Section>
  <Divider />
  <Section label="Review">
    <Switch
      icon={FilePenLine}
      label="Track changes"
      pressed={state.suggesting}
      onPress={(on) => state.canTrack && model?.setSuggesting(on)}
    />
    <Picker
      icon={Eye}
      label="Display for review"
      value={state.markup}
      options={MARKUPS}
      onPick={(markup) => void model?.setMarkup(markup as Markup)}
    />
    <Picker
      icon={PanelRight}
      label="Balloons"
      bare
      value={review.balloons}
      options={BALLOONS}
      onPick={(balloons) => {
        const r = model?.review;
        if (!r) return;
        r.balloons = balloons as Balloons;
        if (!r.open) r.toggle();
      }}
    />
    <Drop icon={CircleCheck} label="Accept" onAction={scoped((s) => model?.review.accept(s))}>
      <MenuItem class="menu-item" value="selection" disabled={!review.changes}>Accept this change</MenuItem>
      <MenuItem class="menu-item" value="all" disabled={!review.changes}>Accept all changes</MenuItem>
    </Drop>
    <Drop icon={CircleX} label="Reject" onAction={scoped((s) => model?.review.reject(s))}>
      <MenuItem class="menu-item" value="selection" disabled={!review.changes}>Reject this change</MenuItem>
      <MenuItem class="menu-item" value="all" disabled={!review.changes}>Reject all changes</MenuItem>
    </Drop>
    <Action icon={MessageSquarePlus} label="New comment" onClick={() => model?.review.startComment()} />
    <Switch icon={MessagesSquare} label="Show comments" pressed={review.open} onPress={() => model?.review.toggle()} />
  </Section>
</DockFrame>
