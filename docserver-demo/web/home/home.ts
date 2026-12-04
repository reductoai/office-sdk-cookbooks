/** Pure rules for the home page's file list: list queries, date groups and the clean-up set. */
import { DEFAULT_NAME, type FileKind, type FileView } from "../../shared/protocol.ts";

export type FileFilter = "all" | FileKind | "shared";

export const FILTERS: readonly { value: FileFilter; label: string }[] = [
  { value: "all", label: "All" },
  { value: "docx", label: "Documents" },
  { value: "pptx", label: "Presentations" },
  { value: "xlsx", label: "Workbooks" },
  { value: "shared", label: "Shared with me" },
];

type Listed = Pick<FileView, "kind" | "name" | "owner" | "role" | "createdAt" | "updatedAt">;

/** The `/api/files` query string for one page of a filter and search. */
export function listSearch(filter: FileFilter, query: string, cursor?: string | null): string {
  const params = new URLSearchParams();
  if (filter === "shared") params.set("shared", "1");
  else if (filter !== "all") params.set("kind", filter);
  if (query.trim()) params.set("q", query.trim());
  if (cursor) params.set("cursor", cursor);
  const search = params.toString();
  return search ? `?${search}` : "";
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

export function groupByDate<T extends Pick<FileView, "updatedAt">>(
  files: readonly T[],
  now: number,
): { label: string; files: T[] }[] {
  const groups: { label: string; files: T[] }[] = [];
  for (const file of files) {
    const label = dateGroup(file.updatedAt, now);
    const last = groups.at(-1);
    if (last?.label === label) last.files.push(file);
    else groups.push({ label, files: [file] });
  }
  return groups;
}

/** The ids from `anchor` to `target` in list order, both ends included; just `target` when the anchor left the list. */
export function idRange(ids: readonly string[], anchor: string | null, target: string): string[] {
  const from = anchor === null ? -1 : ids.indexOf(anchor);
  const to = ids.indexOf(target);
  if (from < 0 || to < 0) return [target];
  return ids.slice(Math.min(from, to), Math.max(from, to) + 1);
}

/** Splits ids into batches the delete endpoint takes in one call. */
export function batches<T>(items: readonly T[], size = 200): T[][] {
  const out: T[][] = [];
  for (let i = 0; i < items.length; i += size) out.push(items.slice(i, i + size));
  return out;
}

/** A blank file is stored within a second of its row; the first edit lands after the settle debounce. */
const UNTOUCHED_MS = 3_000;

/** Untitled, owned and never written to since it was made. */
export function isEmptyUntitled(file: Listed): boolean {
  return (
    file.role === "owner" &&
    file.name === DEFAULT_NAME[file.kind] &&
    file.updatedAt - file.createdAt < UNTOUCHED_MS
  );
}
