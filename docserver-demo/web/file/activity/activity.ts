/** The Activity pane's model: the session log as sessions, writer groups and plain rows. */
import type {
  FileKind,
  LiveEvent,
  LiveExecEvent,
  LiveExecRun,
  LiveVersion,
} from "../../../shared/protocol.ts";
import { formatBytes, versionLabel } from "../../lib/format.ts";

/** A quiet spell this long starts a new session heading. */
const SESSION_GAP_MS = 30 * 60_000;
const PREVIEW_CHARS = 80;
const UNNAMED = "unnamed";

export type RunningExec = LiveExecRun;

type ActivityTone = "write" | "read" | "failed" | "running" | "note";

export type ActivityRow = {
  key: string;
  at: number;
  tone: ActivityTone;
  text: string;
  /** A second, quieter line: a preview, a reason, a size. */
  detail?: string;
  version?: string;
  exec?: LiveExecEvent;
};

export type ActivityGroup = {
  key: string;
  author: string;
  from: number;
  to: number;
  rows: ActivityRow[];
  /** Set on the first group after a quiet spell; `newDay` when the date changed too. */
  session: { at: number; newDay: boolean } | null;
};

type Entry = {
  author: string;
  row: ActivityRow;
  saves?: number;
  versions?: [string, string];
};

const BLOCK_UNIT: Record<FileKind, string> = { docx: "¶", pptx: "slide ", xlsx: "sheet " };

function clip(text: string): string {
  const clean = text.replace(/\s+/g, " ").trim();
  return clean.length > PREVIEW_CHARS ? `${clean.slice(0, PREVIEW_CHARS - 1)}…` : clean;
}

function firstLine(text: string): string {
  return clip(text.split("\n").find((line) => line.trim()) ?? "");
}

/** Body blocks as a person counts paragraphs: one-based, runs collapsed. */
function blocksText(blocks: readonly number[] | undefined, unit = "¶"): string {
  const sorted = [...new Set(blocks ?? [])].sort((a, b) => a - b);
  if (sorted.length === 0) return "the document";
  if (sorted.length > 3 && sorted.at(-1)! - sorted[0]! + 1 !== sorted.length) {
    return `${sorted.length} blocks`;
  }
  const runs: string[] = [];
  let start = sorted[0]!;
  let prev = start;
  for (const n of [...sorted.slice(1), Number.NaN]) {
    if (n === prev + 1) {
      prev = n;
      continue;
    }
    runs.push(start === prev ? `${unit}${start + 1}` : `${unit}${start + 1}–${prev + 1}`);
    start = prev = n;
  }
  return runs.join(", ");
}

/** What a call that wrote nothing looked at, read off the helpers it called. */
function readText(code: string): string {
  const render = /renderPage\(\s*(\d+)/.exec(code);
  if (render) return `Rendered page ${render[1]}`;
  const page = /readPage\(\s*(\d+)/.exec(code);
  if (page) return `Read page ${page[1]}`;
  const search = /\.search\(\s*(["'`])(.{1,40}?)\1/.exec(code);
  if (search) return `Searched “${search[2]}”`;
  return "Read the document";
}

function ownPreview(_event: LiveExecEvent): string | undefined {
  return undefined;
}

function changedText(event: LiveExecEvent, unit: string): string {
  return blocksText(event.dirtyBlocks, unit);
}

function sentence(reason: string, then: string): string {
  return `${reason}${/[.…]$/.test(reason) ? "" : "."} ${then}`;
}

function failedRow(event: LiveExecEvent, label: (n: number) => string, unit: string): ActivityRow {
  const base = { key: `e${event.seq}`, at: event.at, exec: event, tone: "failed" as const };
  const reason = firstLine(event.result).split(/(?<=\.) /)[0] || "The call failed";
  if (event.documentChanged) {
    return {
      ...base,
      text: event.intent ?? `Changed ${changedText(event, unit)}`,
      detail: sentence(reason, "The change was kept."),
      version: label(event.version),
    };
  }
  return event.intent
    ? { ...base, text: event.intent, detail: sentence(reason, "Nothing changed.") }
    : { ...base, text: reason, detail: "Nothing changed." };
}

/** The writer's intent leads when it gave one; what the call touched follows it. */
function execRow(event: LiveExecEvent, label: (n: number) => string, unit: string): ActivityRow {
  if (!event.ok) return failedRow(event, label, unit);
  const base = { key: `e${event.seq}`, at: event.at, exec: event };
  if (!event.documentChanged) {
    return { ...base, tone: "read", text: event.intent ?? readText(event.code) };
  }
  const where = changedText(event, unit);
  return {
    ...base,
    tone: "write",
    text: event.intent ?? `Changed ${where}`,
    detail: event.intent ? `Changed ${where}` : ownPreview(event),
    version: label(event.version),
  };
}

function eventEntry(event: LiveEvent, label: (n: number) => string, unit: string): Entry {
  const author = event.author;
  if (event.type === "exec") return { author, row: execRow(event, label, unit) };
  const base = { key: `e${event.seq}`, at: event.at, tone: "note" as const };
  if (event.type === "revert") {
    return {
      author,
      row: {
        ...base,
        text: `Restored ${label(event.to)}`,
        version: label(event.version),
      },
    };
  }
  const text = event.blank ? `Started ${event.name}` : `Uploaded ${event.name}`;
  const detail = event.blank ? "Blank document" : formatBytes(event.size);
  return {
    author,
    row: { ...base, text, detail, version: label(event.version) },
  };
}

/** Editor saves leave no event, only versions: those of kind "edit", or, before kinds were stored, those no event made. */
function editEntries(events: readonly LiveEvent[], versions: readonly LiveVersion[]): Entry[] {
  const made = new Set(
    events.filter((e) => e.type !== "exec" || e.documentChanged).map((e) => e.version),
  );
  return versions
    .filter((entry) => entry.kind === "edit" || (!entry.kind && !made.has(entry.version)))
    .map((entry) => {
      const label = versionLabel(versions, entry.version);
      return {
        author: entry.author,
        saves: entry.edits,
        versions: [label, label],
        row: {
          key: `v${entry.version}`,
          at: entry.since ?? entry.at,
          tone: "write",
          text: "Edited in the editor",
        },
      };
    });
}

function editRow(entry: Entry): ActivityRow {
  const [first, last] = entry.versions!;
  const saves = entry.saves ?? 1;
  return {
    ...entry.row,
    detail: saves > 1 ? `${saves} saves` : undefined,
    version: first === last ? first : `${first}–${last}`,
  };
}

/** Consecutive editor saves by one writer read as one row. */
function foldEdits(entries: Entry[]): Entry[] {
  const out: Entry[] = [];
  for (const entry of entries) {
    const last = out.at(-1);
    if (entry.saves !== undefined && last?.saves !== undefined && last.author === entry.author) {
      last.saves += entry.saves;
      last.versions = [last.versions![0], entry.versions![1]];
    } else out.push({ ...entry });
  }
  return out.map((entry) =>
    entry.saves !== undefined ? { ...entry, row: editRow(entry) } : entry,
  );
}

function sameDay(a: number, b: number): boolean {
  return new Date(a).toDateString() === new Date(b).toDateString();
}

export function activityGroups(
  events: readonly LiveEvent[],
  versions: readonly LiveVersion[],
  running: readonly RunningExec[] = [],
  kind: FileKind = "docx",
): ActivityGroup[] {
  const label = (n: number) => versionLabel(versions, n);
  const unit = BLOCK_UNIT[kind];
  const live: Entry[] = running.map((run) => ({
    author: run.author ?? UNNAMED,
    row: { key: `r${run.id}`, at: run.at, tone: "running", text: run.intent ?? "Running…" },
  }));
  const entries = foldEdits(
    [
      ...events.map((event) => eventEntry(event, label, unit)),
      ...editEntries(events, versions),
      ...live,
    ]
      .map((entry, order) => ({ entry, order }))
      .sort((a, b) => a.entry.row.at - b.entry.row.at || a.order - b.order)
      .map(({ entry }) => entry),
  );
  const groups: ActivityGroup[] = [];
  for (const { author, row } of entries) {
    const last = groups.at(-1);
    const gap = last ? row.at - last.to >= SESSION_GAP_MS : true;
    if (last && !gap && last.author === author) {
      last.rows.push(row);
      last.to = row.at;
      continue;
    }
    const session = gap ? { at: row.at, newDay: !last || !sameDay(last.to, row.at) } : null;
    groups.push({
      key: row.key,
      author,
      from: row.at,
      to: row.at,
      rows: [row],
      session,
    });
  }
  return groups;
}
