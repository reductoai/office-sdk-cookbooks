import {
  type ComponentType,
  type CSSProperties,
  createContext,
  type ReactNode,
  type SVGProps,
  useContext,
  useState,
} from "react";
import {
  Menu,
  MenuContent,
  MenuGroup,
  MenuGroupLabel,
  MenuItem,
  MenuItemIndicator,
  MenuRadioGroup,
  MenuRadioItem,
  MenuSeparator,
  MenuTrigger,
} from "@ui-sdk/react/menu";
import {
  NumberInput,
  NumberInputControl,
  NumberInputDecrement,
  NumberInputGroup,
  NumberInputIncrement,
} from "@ui-sdk/react/number-input";
import { Toggle, ToggleGroup } from "@ui-sdk/react/toggle";
import {
  Toolbar,
  ToolbarButton,
  ToolbarGroup,
  ToolbarInput,
  ToolbarSeparator,
} from "@ui-sdk/react/toolbar";
import {
  createTooltipController,
  Tooltip,
  TooltipContent,
  TooltipTrigger,
  type TooltipController,
} from "@ui-sdk/react/tooltip";
import { Check, ChevronDown, Minus, Plus } from "lucide-react";
import type { Dock } from "./dock.ts";

export type LucideIcon = ComponentType<SVGProps<SVGSVGElement>>;

/** What every dock toolbar gets from its shell: where it sits, and whether it has room for labels. */
export type BarPlace = { dock: Dock; labels?: boolean; lead?: ReactNode; trail?: ReactNode };

type Bar = { dock: Dock; labels: boolean; tip: TooltipController<string> };

const BarContext = createContext<Bar | null>(null);

export function useBar(): Bar & { vertical: boolean; compact: boolean } {
  const bar = useContext(BarContext);
  if (!bar) throw new Error("A toolbar item sits outside DockFrame");
  const vertical = bar.dock === "left" || bar.dock === "right";
  return { ...bar, vertical, compact: !bar.labels && bar.dock !== "top" };
}

const TIP_SIDE = { top: "bottom", bottom: "top", left: "right", right: "left" } as const;
export const MENU_SIDE = TIP_SIDE;

export const SWATCHES = [
  { hex: "#000000", label: "Black" },
  { hex: "#FFFFFF", label: "White" },
  { hex: "#44546A", label: "Blue-Gray" },
  { hex: "#4472C4", label: "Blue" },
  { hex: "#ED7D31", label: "Orange" },
  { hex: "#A5A5A5", label: "Gray" },
  { hex: "#FFC000", label: "Gold" },
  { hex: "#70AD47", label: "Green" },
  { hex: "#C00000", label: "Dark Red" },
  { hex: "#FF0000", label: "Red" },
  { hex: "#FFFF00", label: "Yellow" },
  { hex: "#92D050", label: "Light Green" },
  { hex: "#00B050", label: "Green 2" },
  { hex: "#00B0F0", label: "Light Blue" },
  { hex: "#0070C0", label: "Dark Blue" },
  { hex: "#7030A0", label: "Purple" },
] as const;

export const valueIn = <V extends string>(
  items: readonly { value: V }[],
  value: unknown,
): V | undefined => items.find((item) => item.value === value)?.value;

/** The floating toolbar card: docked on top or bottom as a row, on a side as a column. */
export function DockFrame({
  dock,
  labels = false,
  lead,
  trail,
  label,
  disabled,
  children,
}: BarPlace & { label: string; disabled: boolean; children: ReactNode }) {
  const [tip] = useState(() => createTooltipController<string>());
  const vertical = dock === "left" || dock === "right";
  return (
    <BarContext.Provider value={{ dock, labels, tip }}>
      <aside
        className="dock"
        data-dock={dock}
        data-rail={vertical && !labels ? "" : undefined}
        data-labels={labels ? "" : undefined}
        data-joined={lead ? "" : undefined}
      >
        {lead ? <div className="dock-lead">{lead}</div> : null}
        <Toolbar
          className="bar"
          aria-label={label}
          orientation={vertical ? "vertical" : "horizontal"}
          disabled={disabled}
        >
          {children}
        </Toolbar>
        {lead ? <div className="dock-trail">{trail}</div> : null}
        <Tooltip controller={tip} disabled={labels}>
          <TooltipContent<string> className="tip" side={TIP_SIDE[dock]} sideOffset={8}>
            {(tipState) => tipState.payload}
          </TooltipContent>
        </Tooltip>
      </aside>
    </BarContext.Provider>
  );
}

export const Divider = ToolbarSeparator;

export function Section({ label, children }: { label: string; children: ReactNode }) {
  const { labels } = useBar();
  return (
    <ToolbarGroup className="section" aria-label={label}>
      {labels ? (
        <span className="section-title" aria-hidden="true">
          {label}
        </span>
      ) : null}
      {children}
    </ToolbarGroup>
  );
}

export function Face({
  icon: Icon,
  label,
  trail,
}: {
  icon: LucideIcon;
  label: string;
  trail?: ReactNode;
}) {
  const { labels } = useBar();
  return (
    <>
      <Icon className="glyph" aria-hidden="true" />
      {labels ? <span className="label">{label}</span> : null}
      {trail}
    </>
  );
}

export function Action({
  icon,
  label,
  onClick,
  disabled,
}: {
  icon: LucideIcon;
  label: string;
  onClick: () => void;
  disabled?: boolean;
}) {
  const { tip } = useBar();
  return (
    <ToolbarButton
      className="tool"
      aria-label={label}
      disabled={disabled}
      render={<TooltipTrigger controller={tip} payload={label} />}
      onClick={onClick}
    >
      <Face icon={icon} label={label} />
    </ToolbarButton>
  );
}

export function Switch({
  icon,
  label,
  pressed,
  onPress,
}: {
  icon: LucideIcon;
  label: string;
  pressed: boolean;
  onPress: (pressed: boolean) => void;
}) {
  const { tip } = useBar();
  return (
    <Toggle
      className="tool"
      aria-label={label}
      pressed={pressed}
      onPressedChange={onPress}
      render={<TooltipTrigger controller={tip} payload={label} />}
    >
      <Face icon={icon} label={label} />
    </Toggle>
  );
}

/** One of a few, as a row of toggles: alignment. */
export function Segment<V extends string>({
  label,
  items,
  value,
  onChange,
}: {
  label: string;
  items: readonly { value: V; label: string; icon: LucideIcon }[];
  value: string | null | undefined;
  onChange: (value: V | undefined) => void;
}) {
  const { tip, vertical } = useBar();
  return (
    <ToggleGroup
      className="segment"
      aria-label={label}
      orientation={vertical ? "vertical" : "horizontal"}
      value={items.some((item) => item.value === value) ? [value!] : []}
      onValueChange={([next]) => onChange(valueIn(items, next))}
    >
      {items.map((item) => (
        <Toggle
          key={item.value}
          className="tool"
          value={item.value}
          aria-label={item.label}
          render={<TooltipTrigger controller={tip} payload={item.label} />}
        >
          <Face icon={item.icon} label={item.label} />
        </Toggle>
      ))}
    </ToggleGroup>
  );
}

export function Drop({
  icon,
  label,
  onAction,
  swatch,
  children,
}: {
  icon: LucideIcon;
  label: string;
  onAction?: (value: string) => void;
  swatch?: string | null;
  children: ReactNode;
}) {
  const { tip, labels, dock } = useBar();
  const bar =
    swatch === undefined ? null : (
      <span className="swatch-bar" style={{ background: swatch ?? "transparent" }} />
    );
  return (
    <Menu onAction={onAction}>
      <ToolbarButton
        className="tool drop"
        aria-label={label}
        render={<MenuTrigger render={<TooltipTrigger controller={tip} payload={label} />} />}
      >
        <Face
          icon={icon}
          label={label}
          trail={
            <>
              {bar}
              {labels ? <ChevronDown className="caret" aria-hidden="true" /> : null}
            </>
          }
        />
      </ToolbarButton>
      <MenuContent className="menu" side={MENU_SIDE[dock]} align="start" sideOffset={8}>
        {children}
      </MenuContent>
    </Menu>
  );
}

/** A named choice that shows its current value: number format, paragraph style, layout. */
export function Picker({
  icon,
  label,
  value,
  options,
  onPick,
  bare,
}: {
  icon: LucideIcon;
  label: string;
  value: string;
  options: readonly { value: string; label: string; style?: CSSProperties }[];
  onPick: (value: string) => void;
  /** Icon only on a horizontal bar: the value shows in the tooltip and the menu. */
  bare?: boolean;
}) {
  const { dock, tip, labels, vertical } = useBar();
  const shown = options.find((o) => o.value === value)?.label ?? value;
  const text = vertical || bare ? null : <span className="picker-text">{shown}</span>;
  const caret =
    dock === "top" || labels ? <ChevronDown className="caret" aria-hidden="true" /> : null;
  return (
    <Menu>
      <ToolbarButton
        className="tool drop format"
        aria-label={label}
        render={
          <MenuTrigger
            render={<TooltipTrigger controller={tip} payload={`${label}: ${shown}`} />}
          />
        }
      >
        <Face
          icon={icon}
          label={bare ? label : shown}
          trail={
            <>
              {text}
              {caret}
            </>
          }
        />
      </ToolbarButton>
      <MenuContent className="menu" side={MENU_SIDE[dock]} align="start" sideOffset={8}>
        <MenuRadioGroup value={value} onValueChange={(next) => next && onPick(String(next))}>
          <MenuGroupLabel className="menu-label">{label}</MenuGroupLabel>
          {options.map((option) => (
            <MenuRadioItem
              key={option.value}
              className="menu-item"
              value={option.value}
              style={option.style}
              closeOnSelect
            >
              <MenuItemIndicator className="menu-check">
                <Check aria-hidden="true" />
              </MenuItemIndicator>
              {option.label}
            </MenuRadioItem>
          ))}
        </MenuRadioGroup>
      </MenuContent>
    </Menu>
  );
}

export function SizeField({
  value,
  onCommit,
}: {
  value: number | null | undefined;
  onCommit: (size: number) => void;
}) {
  const [draft, setDraft] = useState<number | null>(null);
  return (
    <NumberInput
      className="size"
      value={draft ?? value ?? null}
      min={1}
      max={409}
      step={1}
      smallStep={0.5}
      onValueChange={setDraft}
      onValueCommit={(size) => {
        setDraft(null);
        if (size) onCommit(size);
      }}
    >
      <NumberInputGroup className="size-group">
        <NumberInputDecrement className="size-step" aria-label="Smaller">
          <Minus aria-hidden="true" />
        </NumberInputDecrement>
        <ToolbarInput
          render={<NumberInputControl className="size-field" aria-label="Font size" />}
        />
        <NumberInputIncrement className="size-step" aria-label="Larger">
          <Plus aria-hidden="true" />
        </NumberInputIncrement>
      </NumberInputGroup>
    </NumberInput>
  );
}

/** A swatch grid; `none` adds a row that clears the colour, and picks the value "none". */
export function ColorDrop({
  icon,
  label,
  swatch,
  swatches = SWATCHES,
  none,
  onPick,
}: {
  icon: LucideIcon;
  label: string;
  swatch: string | null | undefined;
  swatches?: readonly { hex: string; label: string; value?: string }[];
  none?: string;
  onPick: (value: string) => void;
}) {
  return (
    <Drop icon={icon} label={label} swatch={swatch ?? null} onAction={onPick}>
      <MenuGroup>
        <MenuGroupLabel className="menu-label">{label}</MenuGroupLabel>
        <div className="swatches">
          {swatches.map(({ hex, label: name, value }) => (
            <MenuItem
              key={hex}
              className="swatch"
              value={value ?? hex}
              aria-label={name}
              label={name}
            >
              <span style={{ background: hex }} />
            </MenuItem>
          ))}
        </div>
      </MenuGroup>
      {none ? (
        <>
          <MenuSeparator className="menu-sep" />
          <MenuItem className="menu-item" value="none">
            {none}
          </MenuItem>
        </>
      ) : null}
    </Drop>
  );
}
