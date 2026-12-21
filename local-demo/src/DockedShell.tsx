import type { ReactNode } from "react";
import { flushSync } from "react-dom";
import {
  MenuGroupLabel,
  MenuItemIcon,
  MenuItemIndicator,
  MenuRadioGroup,
  MenuRadioItem,
  MenuSeparator,
  MenuShortcut,
} from "@ui-sdk/react/menu";
import { Resizable, ResizableHandle, ResizablePanel } from "@ui-sdk/react/resizable";
import { useShortcut, useShortcutHint } from "@ui-sdk/react/shortcuts";
import {
  SegmentedControl,
  SegmentedControlIndicator,
  SegmentedControlItem,
} from "@ui-sdk/react/segmented-control";
import { Check, CircleAlert, PanelBottom, PanelLeft, PanelRight, PanelTop } from "lucide-react";
import type { BarPlace } from "./dock-kit.tsx";
import { type Dock, JOINED, NARROW, nextDock, useDock, useMedia } from "./dock.ts";
import type { FileKind } from "./kinds.ts";
import { ThemeGroup } from "./ThemeMenu.tsx";

export type DockActions = {
  name: string;
  kind: FileKind;
  error?: string;
  title: (settings: ReactNode) => ReactNode;
};

const DOCK_ITEMS = [
  { value: "top", label: "Dock toolbar on top", icon: PanelTop },
  { value: "bottom", label: "Float toolbar at the bottom", icon: PanelBottom },
  { value: "left", label: "Dock toolbar on the left", icon: PanelLeft },
  { value: "right", label: "Dock toolbar on the right", icon: PanelRight },
] as const;

const RAIL = "48px";

function animated(update: () => void): void {
  if (!document.startViewTransition) return update();
  document.startViewTransition(() => flushSync(update));
}

/**
 * The floating layout every editor shares: a toolbar card docked on any side, the file's card beside it.
 * `bar` draws the kind's toolbar for a place; `children` is the editor, without its own toolbar.
 */
export function DockedShell({
  actions,
  error,
  bar,
  children,
}: {
  actions: DockActions;
  error: string;
  bar: (place: BarPlace) => ReactNode;
  children: ReactNode;
}) {
  const [dock, setDock] = useDock();
  const narrow = useMedia(NARROW);
  const wide = useMedia(JOINED);
  const shown = narrow ? "bottom" : dock;
  const joined = shown === "top" && wide;
  const side = shown === "left" || shown === "right";
  const moveDock = (next: string | null): void => animated(() => setDock(next));
  const shownError = error || actions.error || "";

  useShortcut("alt+shift+d", () => moveDock(nextDock(dock)), {
    description: "Move the toolbar",
    allowInInput: true,
    when: () => !matchMedia(NARROW).matches,
  });

  const title = actions.title(
    <>
      <DockGroup dock={dock} onDock={moveDock} />
      <MenuSeparator className="menu-sep" />
      <ThemeGroup />
    </>,
  );

  const sheet = (
    <ResizablePanel key="sheet" id="sheet" className="pane" minSize="320px">
      <main className="sheet" data-kind={actions.kind}>
        {joined ? null : (
          <TitleBar
            title={title}
            error={shownError}
            dock={narrow ? null : dock}
            onDock={moveDock}
          />
        )}
        {children}
      </main>
    </ResizablePanel>
  );
  const panes = side
    ? [
        <ResizablePanel
          key={`dock-${shown}`}
          id={`dock-${shown}`}
          className="pane"
          defaultSize={shown === "left" ? RAIL : "232px"}
          minSize="176px"
          maxSize="320px"
          collapsible
          collapsedSize={RAIL}
        >
          {({ collapsed }) => bar({ dock: shown, labels: !collapsed })}
        </ResizablePanel>,
        <ResizableHandle key="handle" className="handle" aria-label="Resize toolbar" />,
        sheet,
      ]
    : [sheet];

  return (
    <div className="shell" data-dock={shown} data-kind={actions.kind}>
      <title>{actions.name}</title>
      {side
        ? null
        : bar({
            dock: shown,
            lead: joined ? title : null,
            trail: joined ? <ErrorMark error={shownError} /> : null,
          })}
      <Resizable className="split" autoSaveId="sheet-dock:split">
        {shown === "right" ? panes.toReversed() : panes}
      </Resizable>
    </div>
  );
}

function TitleBar({
  title,
  error,
  dock,
  onDock,
}: {
  title: ReactNode;
  error: string;
  dock: Dock | null;
  onDock: (dock: string | null) => void;
}) {
  const hint = useShortcutHint("alt+shift+d");
  return (
    <header className="titlebar">
      {title}
      {error ? <span className="titlebar-error">{error}</span> : null}
      <span className="titlebar-spacer" />
      {dock ? (
        <SegmentedControl
          className="dock-switch"
          aria-label="Toolbar position"
          aria-keyshortcuts={hint.ariaKeyshortcuts}
          title={`Toolbar position (${hint.text} cycles)`}
          value={dock}
          onValueChange={onDock}
        >
          <SegmentedControlIndicator />
          {DOCK_ITEMS.map(({ value, label, icon: Icon }) => (
            <SegmentedControlItem key={value} value={value} aria-label={label}>
              <Icon aria-hidden="true" />
            </SegmentedControlItem>
          ))}
        </SegmentedControl>
      ) : null}
    </header>
  );
}

function DockGroup({ dock, onDock }: { dock: Dock; onDock: (dock: string | null) => void }) {
  const hint = useShortcutHint("alt+shift+d");
  return (
    <MenuRadioGroup value={dock} onValueChange={onDock}>
      <MenuGroupLabel className="menu-label">Toolbar position</MenuGroupLabel>
      {DOCK_ITEMS.map(({ value, label, icon: Icon }) => (
        <MenuRadioItem key={value} className="menu-item" value={value} closeOnSelect>
          <MenuItemIcon className="menu-icon">
            <Icon />
          </MenuItemIcon>
          <span className="menu-text">{label}</span>
          {value === dock ? (
            <MenuShortcut className="menu-shortcut">{hint.text}</MenuShortcut>
          ) : null}
          <MenuItemIndicator className="menu-check">
            <Check aria-hidden="true" />
          </MenuItemIndicator>
        </MenuRadioItem>
      ))}
    </MenuRadioGroup>
  );
}

function ErrorMark({ error }: { error: string }): ReactNode {
  if (!error) return null;
  return (
    <span className="dock-error" role="alert" title={error}>
      <CircleAlert aria-hidden="true" />
      <span className="dock-error-text">{error}</span>
    </span>
  );
}
