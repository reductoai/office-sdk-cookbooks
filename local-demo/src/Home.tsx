import { type DragEvent, Suspense, use, useState } from "react";
import { Menu, MenuContent, MenuItem, MenuItemIcon, MenuTrigger } from "@ui-sdk/react/menu";
import {
  SegmentedControl,
  SegmentedControlIndicator,
  SegmentedControlItem,
} from "@ui-sdk/react/segmented-control";
import {
  Copy,
  Download,
  Ellipsis,
  HardDrive,
  LayoutGrid,
  List,
  Pencil,
  Search,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import { useShortcut } from "@ui-sdk/react/shortcuts";
import { confirmDelete } from "./confirm.tsx";
import { type FileKind, KIND_LIST, KINDS } from "./kinds.ts";
import { NameField } from "./NameField.tsx";
import { ThemeButton } from "./ThemeMenu.tsx";
import { go, hrefOf } from "./route.ts";
import {
  createFile,
  downloadFile,
  duplicateFile,
  type FileMeta,
  importFiles,
  newName,
  pickFiles,
  removeFile,
  removeFiles,
  renameFile,
  usageResource,
  useFiles,
} from "./store.ts";
import { type Template, TEMPLATES } from "./templates.ts";

const relative = new Intl.RelativeTimeFormat(undefined, { numeric: "auto" });
const STEPS: readonly [Intl.RelativeTimeFormatUnit, number][] = [
  ["second", 60],
  ["minute", 60],
  ["hour", 24],
  ["day", 7],
  ["week", 4.35],
  ["month", 12],
  ["year", Infinity],
];

function ago(time: number): string {
  let value = (time - Date.now()) / 1000;
  for (const [unit, size] of STEPS) {
    if (Math.abs(value) < size) {
      return unit === "second" ? "just now" : relative.format(Math.round(value), unit);
    }
    value /= size;
  }
  return "";
}

function sizeOf(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

const open = (file: FileMeta): void => go({ page: "file", id: file.id });

type Filter = FileKind | "all";

const isFilter = (value: string | null): value is Filter =>
  value === "all" || KIND_LIST.some((k) => k.kind === value);

export function Home() {
  const files = useFiles();
  const [query, setQuery] = useState("");
  const [filter, setFilter] = useState<Filter>("all");
  const [dragging, setDragging] = useState(false);
  const [view, setView] = useView();
  const q = query.trim().toLowerCase();
  const shown = files?.filter(
    (f) => (filter === "all" || f.kind === filter) && (!q || f.name.toLowerCase().includes(q)),
  );
  const selection = useSelection(view === "list" ? (shown ?? []) : []);

  async function start(template: Template): Promise<void> {
    const name = newName(template.kind, files ?? []);
    open(await createFile(name, template.kind, await template.bytes()));
  }

  async function take(picked: readonly File[]): Promise<void> {
    const made = await importFiles(picked);
    if (made.length === 1) open(made[0]!);
  }

  const over = (event: DragEvent): void => {
    if (!event.dataTransfer.types.includes("Files")) return;
    event.preventDefault();
    setDragging(true);
  };

  return (
    <div
      className="home"
      data-dragging={dragging ? "" : undefined}
      onDragOver={over}
      onDragLeave={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setDragging(false);
      }}
      onDrop={(event) => {
        event.preventDefault();
        setDragging(false);
        void take([...event.dataTransfer.files]);
      }}
    >
      <title>Office</title>
      <header className="home-bar">
        <span className="brand">
          <LayoutGrid aria-hidden="true" />
          Office
        </span>
        <label className="search">
          <Search aria-hidden="true" />
          <input
            type="search"
            placeholder="Search files"
            aria-label="Search files"
            value={query}
            onChange={(event) => setQuery(event.target.value)}
          />
        </label>
        <button type="button" className="chip" onClick={() => void pickFiles().then(take)}>
          <Upload aria-hidden="true" />
          <span className="chip-text">Import</span>
        </button>
        <ThemeButton />
      </header>

      <main className="home-body">
        <section aria-labelledby="new-heading">
          <h2 id="new-heading" className="home-heading">
            New
          </h2>
          <div className="templates">
            {TEMPLATES.map((template) => {
              const Icon = KINDS[template.kind].icon;
              return (
                <button
                  key={template.id}
                  type="button"
                  className="template"
                  onClick={() => void start(template)}
                >
                  <span className="template-face" data-kind={template.kind}>
                    <Icon aria-hidden="true" />
                  </span>
                  <span className="template-label">{template.label}</span>
                </button>
              );
            })}
          </div>
        </section>

        <section aria-labelledby="recent-heading">
          <div className="home-row">
            <h2 id="recent-heading" className="home-heading">
              {q ? "Results" : "Recent"}
            </h2>
            {selection.picked.length ? (
              <SelectionBar selection={selection} />
            ) : (
              <>
                <span className="home-spacer" />
                <SegmentedControl
                  className="kind-filter"
                  aria-label="Show"
                  value={filter}
                  onValueChange={(value) => isFilter(value) && setFilter(value)}
                >
                  <SegmentedControlIndicator />
                  <SegmentedControlItem value="all">All</SegmentedControlItem>
                  {KIND_LIST.map(({ kind, label }) => (
                    <SegmentedControlItem key={kind} value={kind}>
                      {label}
                    </SegmentedControlItem>
                  ))}
                </SegmentedControl>
                <SegmentedControl
                  className="kind-filter view-switch"
                  aria-label="View"
                  value={view}
                  onValueChange={setView}
                >
                  <SegmentedControlIndicator />
                  <SegmentedControlItem value="grid" aria-label="Grid view" title="Grid view">
                    <LayoutGrid aria-hidden="true" />
                  </SegmentedControlItem>
                  <SegmentedControlItem value="list" aria-label="List view" title="List view">
                    <List aria-hidden="true" />
                  </SegmentedControlItem>
                </SegmentedControl>
              </>
            )}
          </div>
          {!shown ? null : shown.length ? (
            <FileList files={shown} view={view} selection={selection} />
          ) : (
            <p className="home-empty">
              {files?.length
                ? "No file matches."
                : "No files yet. Start a new one, or drop Word, Excel or PowerPoint files here."}
            </p>
          )}
        </section>
      </main>

      <footer className="home-foot">
        <span className="home-foot-note">
          <HardDrive aria-hidden="true" />
          <span>
            Files stay in this browser and work offline.
            {files ? (
              <Suspense>
                <StorageUsed files={files} />
              </Suspense>
            ) : null}
          </span>
        </span>
        <a
          className="home-foot-sdk"
          href="https://docs.reducto.ai/office"
          target="_blank"
          rel="noopener noreferrer"
          aria-label="Built with Reducto Office SDK"
        >
          Built with
          <ReductoMark />
          <strong>Office SDK</strong>
        </a>
      </footer>
      <div className="drop-hint" aria-hidden="true">
        <Upload />
        Drop Word, Excel or PowerPoint files to import them
      </div>
    </div>
  );
}

type View = "grid" | "list";

const VIEW_KEY = "sheet-dock:view";

const isView = (value: unknown): value is View => value === "grid" || value === "list";

function useView(): [View, (view: string | null) => void] {
  const [view, setView] = useState<View>(() => {
    const value = localStorage.getItem(VIEW_KEY);
    return isView(value) ? value : "grid";
  });
  const choose = (next: string | null): void => {
    if (!isView(next)) return;
    localStorage.setItem(VIEW_KEY, next);
    setView(next);
  };
  return [view, choose];
}

const DAY_MS = 86_400_000;

function startOfDay(at: number): number {
  const day = new Date(at);
  day.setHours(0, 0, 0, 0);
  return day.getTime();
}

/** The heading a row sits under, by local calendar day. */
function dateGroup(at: number, now: number): string {
  const days = Math.round((startOfDay(now) - startOfDay(at)) / DAY_MS);
  if (days <= 0) return "Today";
  if (days === 1) return "Yesterday";
  if (days < 7) return "Previous 7 days";
  if (days < 30) return "Previous 30 days";
  return "Earlier";
}

function groupByDate(files: readonly FileMeta[]): { label: string; files: FileMeta[] }[] {
  const now = Date.now();
  const groups: { label: string; files: FileMeta[] }[] = [];
  for (const file of files) {
    const label = dateGroup(file.modified, now);
    const last = groups.at(-1);
    if (last?.label === label) last.files.push(file);
    else groups.push({ label, files: [file] });
  }
  return groups;
}

/** The ids from `anchor` to `target` in list order, both ends included; just `target` when the anchor left the list. */
function idRange(ids: readonly string[], anchor: string | null, target: string): string[] {
  const from = anchor === null ? -1 : ids.indexOf(anchor);
  const to = ids.indexOf(target);
  if (from < 0 || to < 0) return [target];
  return ids.slice(Math.min(from, to), Math.max(from, to) + 1);
}

type Selection = {
  picked: FileMeta[];
  all: boolean;
  has: (id: string) => boolean;
  toggle: (id: string, range: boolean) => void;
  toggleAll: () => void;
  clear: () => void;
};

/** Checked rows among `files`; a shift-click sets the whole run from the last clicked row. */
function useSelection(files: readonly FileMeta[]): Selection {
  const [selected, setSelected] = useState<ReadonlySet<string>>(() => new Set());
  const [anchor, setAnchor] = useState<string | null>(null);
  const ids = files.map((file) => file.id);
  const picked = files.filter((file) => selected.has(file.id));
  const all = files.length > 0 && picked.length === files.length;

  const clear = (): void => {
    setSelected(new Set());
    setAnchor(null);
  };

  useShortcut("escape", clear, {
    description: "Clear selection",
    when: () => picked.length > 0,
  });

  return {
    picked,
    all,
    has: (id) => selected.has(id),
    toggle: (id, range) => {
      const on = !selected.has(id);
      const next = new Set(selected);
      for (const each of range ? idRange(ids, anchor, id) : [id]) {
        if (on) next.add(each);
        else next.delete(each);
      }
      setSelected(next);
      setAnchor(id);
    },
    toggleAll: () => (all ? clear() : setSelected(new Set(ids))),
    clear,
  };
}

function SelectionBar({ selection }: { selection: Selection }) {
  const { picked, clear } = selection;

  async function remove(): Promise<void> {
    const label = picked.length === 1 ? picked[0]!.name : `${picked.length} files`;
    if (!(await confirmDelete(label))) return;
    await removeFiles(picked.map((file) => file.id));
    clear();
  }

  return (
    <div className="selection-bar" role="toolbar" aria-label="Selected files">
      <button
        type="button"
        className="selection-button icon"
        onClick={clear}
        title="Clear selection (Esc)"
        aria-label="Clear selection"
      >
        <X aria-hidden="true" />
      </button>
      <span className="selection-count" aria-live="polite">
        {picked.length} selected
      </span>
      <span className="home-spacer" />
      <button type="button" className="selection-button danger" onClick={() => void remove()}>
        <Trash2 aria-hidden="true" />
        Delete
      </button>
    </div>
  );
}

function FileList({
  files,
  view,
  selection,
}: {
  files: readonly FileMeta[];
  view: View;
  selection: Selection;
}) {
  if (view === "grid") {
    return (
      <ul className="files">
        {files.map((file) => (
          <FileCard key={file.id} file={file} />
        ))}
      </ul>
    );
  }
  const { picked, all } = selection;
  return (
    <table className="rows" data-selecting={picked.length ? "" : undefined}>
      <thead>
        <tr>
          <th className="pick-col">
            <input
              type="checkbox"
              className="pick"
              aria-label="Select all files"
              title="Select all files"
              checked={all}
              ref={(box) => {
                if (box) box.indeterminate = picked.length > 0 && !all;
              }}
              onChange={selection.toggleAll}
            />
          </th>
          <th>Name</th>
          <th>Updated</th>
          <th className="size-col">Size</th>
          <th className="actions-col" aria-label="Actions" />
        </tr>
      </thead>
      {groupByDate(files).map((group) => (
        <tbody key={group.label}>
          <tr className="group">
            <th colSpan={5}>{group.label}</th>
          </tr>
          {group.files.map((file) => (
            <FileRow key={file.id} file={file} selection={selection} />
          ))}
        </tbody>
      ))}
    </table>
  );
}

/** The file name, or an inline rename box while renaming. */
function FileName({
  file,
  renaming,
  onDone,
  className,
}: {
  file: FileMeta;
  renaming: boolean;
  onDone: () => void;
  className: string;
}) {
  if (!renaming) {
    return (
      <span className={className} title={file.name}>
        {file.name}
      </span>
    );
  }
  return (
    <NameField
      name={file.name}
      kind={file.kind}
      onDone={(name) => {
        onDone();
        if (name) void renameFile(file.id, name);
      }}
    />
  );
}

function FileMenu({ file, onRename }: { file: FileMeta; onRename: () => void }) {
  async function act(action: string): Promise<void> {
    if (action === "rename") return onRename();
    if (action === "duplicate") return void (await duplicateFile(file.id));
    if (action === "download") return downloadFile(file.id);
    if (action === "delete" && (await confirmDelete(file.name))) await removeFile(file.id);
  }

  return (
    <Menu onAction={(value) => void act(String(value))}>
      <MenuTrigger className="card-menu" aria-label={`More for ${file.name}`}>
        <Ellipsis aria-hidden="true" />
      </MenuTrigger>
      <MenuContent className="menu" side="bottom" align="end" sideOffset={6}>
        <MenuItem className="menu-item" value="rename">
          <MenuItemIcon className="menu-icon">
            <Pencil />
          </MenuItemIcon>
          Rename
        </MenuItem>
        <MenuItem className="menu-item" value="duplicate">
          <MenuItemIcon className="menu-icon">
            <Copy />
          </MenuItemIcon>
          Make a copy
        </MenuItem>
        <MenuItem className="menu-item" value="download">
          <MenuItemIcon className="menu-icon">
            <Download />
          </MenuItemIcon>
          Download
        </MenuItem>
        <MenuItem className="menu-item" value="delete" destructive>
          <MenuItemIcon className="menu-icon">
            <Trash2 />
          </MenuItemIcon>
          Delete
        </MenuItem>
      </MenuContent>
    </Menu>
  );
}

function FileCard({ file }: { file: FileMeta }) {
  const [renaming, setRenaming] = useState(false);
  const Icon = KINDS[file.kind].icon;

  return (
    <li className="card" data-kind={file.kind}>
      <a className="card-link" href={hrefOf({ page: "file", id: file.id })} aria-label={file.name}>
        <span className="card-thumb" data-kind={file.kind}>
          {file.thumb ? <Thumb blob={file.thumb} /> : <Icon aria-hidden="true" />}
        </span>
      </a>
      <div className="card-info">
        <Icon className="card-mark" aria-hidden="true" />
        <div className="card-text">
          <FileName
            file={file}
            renaming={renaming}
            onDone={() => setRenaming(false)}
            className="card-name"
          />
          <span className="card-meta">
            {ago(file.modified)} · {sizeOf(file.size)}
          </span>
        </div>
        <FileMenu file={file} onRename={() => setRenaming(true)} />
      </div>
    </li>
  );
}

function FileRow({ file, selection }: { file: FileMeta; selection: Selection }) {
  const [renaming, setRenaming] = useState(false);
  const Icon = KINDS[file.kind].icon;
  const checked = selection.has(file.id);

  return (
    <tr data-selected={checked ? "" : undefined}>
      <td className="pick-cell">
        <input
          type="checkbox"
          className="pick"
          aria-label={`Select ${file.name}`}
          checked={checked}
          onChange={() => {}}
          onClick={(event) => selection.toggle(file.id, event.shiftKey)}
        />
      </td>
      <td className="row-name">
        {renaming ? (
          <span className="row-rename" data-kind={file.kind}>
            <Icon aria-hidden="true" />
            <FileName file={file} renaming onDone={() => setRenaming(false)} className="" />
          </span>
        ) : (
          <a
            className="row-link"
            data-kind={file.kind}
            href={hrefOf({ page: "file", id: file.id })}
          >
            <Icon aria-hidden="true" />
            <span>{file.name}</span>
          </a>
        )}
      </td>
      <td className="row-meta">{ago(file.modified)}</td>
      <td className="row-meta size-col">{sizeOf(file.size)}</td>
      <td className="row-actions">
        <FileMenu file={file} onRename={() => setRenaming(true)} />
      </td>
    </tr>
  );
}

/** The blob's object URL lives exactly as long as the img that shows it. */
function Thumb({ blob }: { blob: Blob }) {
  return (
    <img
      alt=""
      draggable={false}
      ref={(img) => {
        if (!img) return;
        const url = URL.createObjectURL(blob);
        img.src = url;
        return () => URL.revokeObjectURL(url);
      }}
    />
  );
}

function StorageUsed({ files }: { files: readonly FileMeta[] }) {
  const info = use(usageResource(files));
  if (!info) return null;
  return ` ${sizeOf(info.used)} used${info.persisted ? ", kept under storage pressure" : ""}.`;
}

function ReductoMark() {
  return (
    <svg viewBox="0.5547 1.1221 14.9005 16.793" fill="currentColor" aria-hidden="true">
      <path
        fillRule="evenodd"
        clipRule="evenodd"
        d="M15.4552 1.12207H0.554688V17.9151H9.72298L15.4552 12.1376V1.12207ZM2.01357 2.58095H13.9963V9.81022H8.42687V16.4562H2.01401V9.81022H2.01357V2.58095Z"
      />
    </svg>
  );
}
