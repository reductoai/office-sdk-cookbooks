/** The web app's calls to `/api/*`; the file routes stay in live-client.ts. */
import type { FileKind, FileView, LinkAccess, Me } from "../../shared/protocol.ts";

async function call<T>(method: string, path: string, body?: unknown): Promise<T> {
  const res = await fetch(`/api${path}`, {
    method,
    headers: body === undefined ? {} : { "Content-Type": "application/json" },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
  const data = (await res.json().catch(() => ({}))) as { error?: string };
  if (!res.ok) throw new Error(data.error ?? `HTTP ${res.status}`);
  return data as T;
}

export const me = () => call<Me>("GET", "/me");

/** The name people and agents see on this person's cursor, edits and files. */
export const setName = async (name: string) => (await call<{ name: string }>("PATCH", "/me", { name })).name;

export type FilePage = { files: FileView[]; next: string | null };

/** One page of the person's files; `search` from `listSearch`. */
export const listFiles = (search = "") => call<FilePage>("GET", `/files${search}`);

/** The file this tab shows, or null when the tab cannot reach it. */
export async function fileOf(id: string): Promise<FileView | null> {
  const res = await fetch(`/api/files/${id}`);
  if (!res.ok) return null;
  return ((await res.json()) as { file: FileView }).file;
}

export async function createBlank(kind: FileKind = "docx", name?: string): Promise<FileView> {
  return (await call<{ file: FileView }>("POST", "/files", { name, kind, blank: true })).file;
}

/** A deck or workbook by its extension; anything else (.docx, .doc, .pdf) becomes a Word file. */
export function uploadKind(name: string): FileKind {
  const ext = /\.(pptx|xlsx)$/i.exec(name)?.[1]?.toLowerCase();
  return ext === "pptx" || ext === "xlsx" ? ext : "docx";
}

/** XHR, not fetch: only XHR reports how much of the request body has gone out. */
function put(url: string, body: File, onProgress?: (sent: number) => void): Promise<void> {
  return new Promise((resolve, reject) => {
    const xhr = new XMLHttpRequest();
    xhr.open("PUT", url);
    xhr.upload.onprogress = (event) =>
      event.lengthComputable && onProgress?.(event.loaded / event.total);
    xhr.onerror = () => reject(new Error("network error"));
    xhr.onload = () => {
      if (xhr.status >= 200 && xhr.status < 300) return resolve();
      let reason = "";
      try {
        const data = JSON.parse(xhr.responseText) as { error?: string };
        reason = data.error ?? "";
      } catch {
        // Not JSON: fall back to the status.
      }
      reject(new Error(reason || `upload failed (HTTP ${xhr.status})`));
    };
    xhr.send(body);
  });
}

/** Index the file, then send the bytes to its file over this origin; `onProgress` gets the share sent, 0 to 1. */
export async function uploadFile(
  file: File,
  onProgress?: (sent: number) => void,
): Promise<FileView> {
  const made = await call<{ file: FileView; uploadUrl: string }>("POST", "/files", {
    name: file.name,
    kind: uploadKind(file.name),
  });
  const url = new URL(made.uploadUrl);
  url.searchParams.set("name", file.name);
  await put(`${url.pathname}${url.search}`, file, onProgress);
  return made.file;
}

export async function updateFile(
  id: string,
  change: { name?: string; linkAccess?: LinkAccess },
): Promise<FileView> {
  const file = (await call<{ file: FileView }>("PATCH", `/files/${id}`, change)).file;
  return file;
}

export async function deleteFile(id: string): Promise<{ ok: true }> {
  const done = await call<{ ok: true }>("DELETE", `/files/${id}`);
  return done;
}

/** Deletes the caller's own files among `ids`; the rest come back in `skipped`. */
export async function deleteFiles(ids: readonly string[]) {
  const done = await call<{ deleted: string[]; skipped: string[] }>("DELETE", "/files", { ids });
  return done;
}

