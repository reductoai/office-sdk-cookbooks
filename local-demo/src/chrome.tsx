import { type ReactNode, useState } from "react";
import {
  Menu,
  MenuContent,
  MenuItem,
  MenuItemIcon,
  MenuSeparator,
  MenuTrigger,
} from "@ui-sdk/react/menu";
import { useShortcut } from "@ui-sdk/react/shortcuts";
import {
  Check,
  ChevronDown,
  CircleAlert,
  Copy,
  Download,
  House,
  LoaderCircle,
  type LucideIcon,
  Pencil,
  Trash2,
} from "lucide-react";
import type { SaveStatus } from "./autosave.ts";
import { confirmDelete } from "./confirm.tsx";
import { KINDS } from "./kinds.ts";
import { NameField } from "./NameField.tsx";
import { go } from "./route.ts";
import { downloadFile, duplicateFile, type FileMeta, removeFile, renameFile } from "./store.ts";

type FileAction = "home" | "duplicate" | "download" | "delete";

export type FileActions = {
  meta: FileMeta;
  status: SaveStatus;
  error: string;
  run: (action: FileAction) => void;
};

/** The file commands every editor shares; each flushes pending edits to IndexedDB first. */
export function useFileActions(
  meta: FileMeta,
  status: SaveStatus,
  flush: () => Promise<void>,
  onDiscard?: () => void,
): FileActions {
  const [error, setError] = useState("");

  useShortcut("mod+s", () => void flush(), { description: "Save", allowInInput: true });

  async function run(action: FileAction): Promise<void> {
    await flush();
    if (action === "home") return go({ page: "home" });
    if (action === "duplicate") {
      const copy = await duplicateFile(meta.id);
      if (copy) go({ page: "file", id: copy.id });
      return;
    }
    if (action === "download") return downloadFile(meta.id);
    if (await confirmDelete(meta.name)) {
      onDiscard?.();
      await removeFile(meta.id);
      go({ page: "home" });
    }
  }

  return {
    meta,
    status,
    error,
    run: (action) => void run(action).catch((err: Error) => setError(err.message)),
  };
}

export function HomeButton({ actions }: { actions: FileActions }) {
  return (
    <button
      type="button"
      className="home-button"
      aria-label="All files"
      title="All files"
      onClick={() => actions.run("home")}
    >
      <House aria-hidden="true" />
    </button>
  );
}

const STATUS_TEXT: Record<SaveStatus, string> = {
  saved: "Saved in this browser",
  pending: "Unsaved changes",
  saving: "Saving…",
  failed: "Could not save",
};

function SaveMark({ status }: { status: SaveStatus }) {
  return (
    <span
      className="save-mark"
      data-status={status}
      role="status"
      aria-label={STATUS_TEXT[status]}
      title={STATUS_TEXT[status]}
    >
      {status === "saved" ? <Check aria-hidden="true" /> : null}
      {status === "saving" ? <LoaderCircle aria-hidden="true" /> : null}
      {status === "failed" ? <CircleAlert aria-hidden="true" /> : null}
    </span>
  );
}

const FILE_ITEMS: readonly {
  value: Exclude<FileAction, "home" | "delete">;
  label: string;
  icon: LucideIcon;
}[] = [
  { value: "duplicate", label: "Make a copy", icon: Copy },
  { value: "download", label: "Download", icon: Download },
];

/** The file name as a menu trigger, or an inline rename box while renaming. `extra` adds groups at the end. */
export function FileTitle({ actions, extra }: { actions: FileActions; extra?: ReactNode }) {
  const [renaming, setRenaming] = useState(false);
  const { meta, status } = actions;
  const { icon: Icon } = KINDS[meta.kind];

  if (renaming) {
    return (
      <NameField
        name={meta.name}
        kind={meta.kind}
        onDone={(name) => {
          setRenaming(false);
          if (name) void renameFile(meta.id, name);
        }}
      />
    );
  }
  return (
    <Menu>
      <MenuTrigger className="file" data-kind={meta.kind} aria-label={`File: ${meta.name}`}>
        <Icon className="titlebar-mark" aria-hidden="true" />
        <span className="titlebar-name">{meta.name}</span>
        <SaveMark status={status} />
        <ChevronDown className="caret" aria-hidden="true" />
      </MenuTrigger>
      <MenuContent className="menu" side="bottom" align="start" sideOffset={10}>
        <MenuItem className="menu-item" onSelect={() => setRenaming(true)}>
          <MenuItemIcon className="menu-icon">
            <Pencil />
          </MenuItemIcon>
          Rename
        </MenuItem>
        {FILE_ITEMS.map(({ value, label, icon: ItemIcon }) => (
          <MenuItem key={value} className="menu-item" onSelect={() => actions.run(value)}>
            <MenuItemIcon className="menu-icon">
              <ItemIcon />
            </MenuItemIcon>
            {label}
          </MenuItem>
        ))}
        <MenuItem className="menu-item" destructive onSelect={() => actions.run("delete")}>
          <MenuItemIcon className="menu-icon">
            <Trash2 />
          </MenuItemIcon>
          Delete
        </MenuItem>
        {extra ? <MenuSeparator className="menu-sep" /> : null}
        {extra}
      </MenuContent>
    </Menu>
  );
}

export function ErrorMark({ error }: { error: string }): ReactNode {
  if (!error) return null;
  return (
    <span className="dock-error" role="alert" title={error}>
      <CircleAlert aria-hidden="true" />
      <span className="dock-error-text">{error}</span>
    </span>
  );
}
