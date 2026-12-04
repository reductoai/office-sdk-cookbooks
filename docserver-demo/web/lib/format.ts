/** Pure helpers for the live app: the file id in the URL and version labels. */
import { LIVE_ID_RE, type LiveVersion } from "../../shared/protocol.ts";

export type FileId = string;

/** `/d/<id>` is the app URL; `?live=<id>` works in the dev server. */
export function fileIdFromLocation(location: { pathname: string; search: string }): FileId | null {
  const path = /^\/d\/([0-9a-f]{32})\/?$/.exec(location.pathname);
  if (path) return path[1]!;
  const query = new URLSearchParams(location.search).get("live");
  return query && LIVE_ID_RE.test(query) ? query : null;
}

/** The versions written after `seen`, the one this tab last showed; `null` when there are none. */
export function sinceLastVisit(
  versions: readonly LiveVersion[],
  seen: number | null,
): { base: number; authors: string[] } | null {
  if (seen === null) return null;
  const after = versions.filter((entry) => entry.version > seen);
  if (after.length === 0 || !versions.some((entry) => entry.version <= seen)) return null;
  return {
    base: seen,
    authors: [...new Set(after.map((entry) => entry.author))],
  };
}

/**
 * What a person calls version `n`: its place in the history list. The stored
 * numbers skip the saves that folded into a row, so they read as gaps.
 */
export function versionLabel(versions: readonly LiveVersion[], n: number): string {
  const at = versions.findIndex((entry) => entry.version >= n);
  return at < 0 ? `v${n}` : `v${at + 1}`;
}

/** How long ago a version was written, as a history row shows it. */
export function formatAge(ms: number): string {
  const s = Math.max(0, Math.round(ms / 1000));
  if (s < 60) return "just now";
  if (s < 3600) return `${Math.floor(s / 60)}m ago`;
  if (s < 86400) return `${Math.floor(s / 3600)}h ago`;
  return `${Math.floor(s / 86400)}d ago`;
}

export function formatBytes(size: number): string {
  if (size < 1024) return `${size} B`;
  if (size < 1024 * 1024) return `${(size / 1024).toFixed(0)} KB`;
  return `${(size / (1024 * 1024)).toFixed(1)} MB`;
}
