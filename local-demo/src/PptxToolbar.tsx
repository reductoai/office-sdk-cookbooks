import type { PptxCommand } from "@reductoai/pptx/editor";
import type { PptxEditorModel } from "@reductoai/pptx-editor";
import { usePptxEditor } from "@reductoai/pptx-editor/react";
import { MenuItem, MenuItemIcon } from "@ui-sdk/react/menu";
import {
  AArrowDown,
  AArrowUp,
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  ArrowRight,
  Baseline,
  Bold,
  Circle,
  Copy,
  Highlighter,
  IndentDecrease,
  IndentIncrease,
  Italic,
  LayoutTemplate,
  List,
  ListOrdered,
  PanelsTopLeft,
  Plus,
  Redo2,
  RemoveFormatting,
  Shapes,
  Square,
  SquareRoundCorner,
  Star,
  Table,
  Trash2,
  Triangle,
  Type,
  Underline,
  Undo2,
  Strikethrough,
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

type Run = (command: PptxCommand) => void;
type TextFormat = Extract<PptxCommand, { type: "format" }>["format"];
type ShapeType = Extract<PptxCommand, { type: "addShape" }>["shape"];

const HMM_PER_PT = 2540 / 72;

const ALIGNS = [
  { value: "Left", label: "Align left", icon: AlignLeft },
  { value: "Center", label: "Center", icon: AlignCenter },
  { value: "Right", label: "Align right", icon: AlignRight },
  { value: "Justify", label: "Justify", icon: AlignJustify },
] as const;

const MARKS = [
  { mark: "bold", label: "Bold", icon: Bold },
  { mark: "italic", label: "Italic", icon: Italic },
  { mark: "underline", label: "Underline", icon: Underline },
  { mark: "strikethrough", label: "Strikethrough", icon: Strikethrough },
] as const;

const SHAPES: readonly { value: ShapeType; label: string; icon: LucideIcon }[] = [
  { value: "Rectangle", label: "Rectangle", icon: Square },
  { value: "RoundRectangle", label: "Rounded rectangle", icon: SquareRoundCorner },
  { value: "Ellipse", label: "Oval", icon: Circle },
  { value: "Triangle", label: "Triangle", icon: Triangle },
  { value: "RightArrow", label: "Arrow", icon: ArrowRight },
  { value: "Star5", label: "Star", icon: Star },
];

const TABLES = ["2x2", "3x3", "4x4", "3x5", "5x5"];

type View = NonNullable<PptxEditorModel["view"]>;

const NO_FORMAT = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  size: null as number | null,
  color: "#000000",
  highlight: null as string | null,
};

const NO_VIEW = {
  masters: false,
  align: null as string | null,
  list: "none",
  canPromote: false,
  canDemote: false,
  layout: "",
  layouts: "",
  slides: 0,
  width: 960,
  height: 540,
  canUndo: false,
  canRedo: false,
};

function readView(v: View | null | undefined): typeof NO_VIEW {
  if (!v) return NO_VIEW;
  const list = v.list ?? { kind: "none", canPromote: false, canDemote: false };
  return {
    masters: v.mode === "masters",
    align: v.align ?? null,
    list: list.kind,
    canPromote: list.canPromote,
    canDemote: list.canDemote,
    layout: v.slides[v.slide]?.layout ?? "",
    layouts: v.layouts.map((l) => `${l.part}\n${l.name}`).join("\t"),
    slides: v.slides.length,
    width: v.slideSize.width,
    height: v.slideSize.height,
    canUndo: v.canUndo,
    canRedo: v.canRedo,
  };
}

function readState(m: PptxEditorModel | null) {
  return {
    ...NO_FORMAT,
    ...Object.fromEntries(
      Object.entries(m?.format ?? {}).filter(
        ([key, value]) => key in NO_FORMAT && value !== undefined,
      ),
    ),
    ...readView(m?.view),
    off: !m?.view || m.readOnly,
  };
}

type State = ReturnType<typeof readState>;

const layoutsOf = (state: State): { value: string; label: string }[] =>
  state.layouts
    ? state.layouts.split("\t").map((row) => {
        const [value = "", label = ""] = row.split("\n");
        return { value, label };
      })
    : [];

/** A box centred on the slide, as a share of its width and height, in page hmm. */
function centred(state: State, w: number, h: number) {
  const width = state.width * w * HMM_PER_PT;
  const height = state.height * h * HMM_PER_PT;
  return {
    x: (state.width * HMM_PER_PT - width) / 2,
    y: (state.height * HMM_PER_PT - height) / 2,
    w: width,
    h: height,
  };
}

export function PptxToolbar({ model, ...place }: BarPlace & { model: PptxEditorModel | null }) {
  const state = usePptxEditor(model, readState);

  const run: Run = (command) => {
    if (!model) return;
    void model.run(command);
    requestAnimationFrame(() => model.ui.focusSlide?.());
  };
  const format = (f: TextFormat): void => run({ type: "format", format: f });

  return (
    <DockFrame {...place} label="Home" disabled={state.off}>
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
      <Section label="Slides">
        <Switch
          icon={PanelsTopLeft}
          label="Slide Master"
          pressed={state.masters}
          onPress={(on) => run({ type: "setMode", mode: on ? "masters" : "slides" })}
        />
        <Action
          icon={Plus}
          label="New slide"
          disabled={state.masters}
          onClick={() => run({ type: "addSlide" })}
        />
        <Picker
          icon={LayoutTemplate}
          label="Layout"
          value={state.layout}
          options={layoutsOf(state)}
          onPick={(layout) => run({ type: "setLayout", layout })}
        />
        <Action
          icon={Copy}
          label="Duplicate slide"
          disabled={state.masters}
          onClick={() => run({ type: "duplicateSlide" })}
        />
        <Action
          icon={Trash2}
          label="Delete slide"
          disabled={state.masters || state.slides < 2}
          onClick={() => run({ type: "deleteSlide" })}
        />
      </Section>
      <Divider />
      <FontGroup state={state} format={format} run={run} />
      <Divider />
      <Section label="Paragraph">
        <Segment
          label="Alignment"
          items={ALIGNS}
          value={state.align}
          onChange={(align) => align && run({ type: "align", align })}
        />
        <Switch
          icon={List}
          label="Bullets"
          pressed={state.list === "bullet"}
          onPress={() => run({ type: "toggleList", kind: "bullet" })}
        />
        <Switch
          icon={ListOrdered}
          label="Numbering"
          pressed={state.list === "number"}
          onPress={() => run({ type: "toggleList", kind: "number" })}
        />
        <Action
          icon={IndentDecrease}
          label="Decrease list level"
          disabled={!state.canPromote}
          onClick={() => run({ type: "listLevel", by: -1 })}
        />
        <Action
          icon={IndentIncrease}
          label="Increase list level"
          disabled={!state.canDemote}
          onClick={() => run({ type: "listLevel", by: 1 })}
        />
      </Section>
      <Divider />
      <Section label="Insert">
        <Action
          icon={Type}
          label="Text box"
          onClick={() =>
            run({ type: "addTextBox", frame: centred(state, 0.5, 0.12), text: "Text" })
          }
        />
        <Drop
          icon={Shapes}
          label="Shapes"
          onAction={(value) => {
            const shape = valueIn(SHAPES, value);
            if (shape) run({ type: "addShape", shape, frame: centred(state, 0.2, 0.32) });
          }}
        >
          {SHAPES.map(({ value, label, icon: Icon }) => (
            <MenuItem key={value} className="menu-item" value={value}>
              <MenuItemIcon className="menu-icon">
                <Icon />
              </MenuItemIcon>
              {label}
            </MenuItem>
          ))}
        </Drop>
        <Drop
          icon={Table}
          label="Table"
          onAction={(value) => {
            const [rows, cols] = value.split("x").map(Number);
            if (rows && cols) run({ type: "addTable", rows, cols });
          }}
        >
          {TABLES.map((size) => (
            <MenuItem key={size} className="menu-item" value={size}>
              {size.replace("x", " × ")} table
            </MenuItem>
          ))}
        </Drop>
      </Section>
    </DockFrame>
  );
}

function FontGroup({
  state,
  format,
  run,
}: {
  state: State;
  format: (f: TextFormat) => void;
  run: Run;
}) {
  const { compact } = useBar();
  const step = (by: 1 | -1): void =>
    format({ size: Math.max(1, Math.round((state.size ?? 18) + by * 2)) });
  return (
    <Section label="Font">
      {compact ? (
        <>
          <Action icon={AArrowUp} label="Increase font size" onClick={() => step(1)} />
          <Action icon={AArrowDown} label="Decrease font size" onClick={() => step(-1)} />
        </>
      ) : (
        <SizeField value={state.size} onCommit={(size) => format({ size })} />
      )}
      {MARKS.map(({ mark, label, icon }) => (
        <Switch
          key={mark}
          icon={icon}
          label={label}
          pressed={state[mark]}
          onPress={(on) => format({ [mark]: on })}
        />
      ))}
      <ColorDrop
        icon={Baseline}
        label="Font color"
        swatch={state.color}
        onPick={(color) => format({ color })}
      />
      <ColorDrop
        icon={Highlighter}
        label="Highlight"
        swatch={state.highlight}
        none="No color"
        onPick={(value) => format({ highlight: value === "none" ? null : value })}
      />
      <Action
        icon={RemoveFormatting}
        label="Clear formatting"
        onClick={() => run({ type: "clearFormatting" })}
      />
    </Section>
  );
}
