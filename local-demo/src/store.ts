import { type DBSchema, type IDBPDatabase, openDB } from "idb";
import { useSyncExternalStore } from "react";
import { ACCEPT, type FileKind, KINDS, kindOf, stemOf, withExtension } from "./kinds.ts";

export type FileMeta = {
  id: string;
  name: string;
  kind: FileKind;
  size: number;
  created: number;
  modified: number;
  thumb?: Blob;
};

export type StoredFile = { meta: FileMeta; bytes: Uint8Array };

interface Schema extends DBSchema {
  files: { key: string; value: FileMeta; indexes: { modified: number } };
}

const DB_NAME = "sheet-dock";
const OPFS_DIR = "files";

let opening: Promise<IDBPDatabase<Schema>> | null = null;

const db = (): Promise<IDBPDatabase<Schema>> =>
  (opening ??= openDB<Schema>(DB_NAME, 2, {
    upgrade(database, oldVersion) {
      if (oldVersion < 1) {
        database.createObjectStore("files", { keyPath: "id" }).createIndex("modified", "modified");
      }
      if (database.objectStoreNames.contains("blobs" as never)) {
        database.deleteObjectStore("blobs" as never);
      }
    },
  }));

// File bytes live in OPFS (`files/<id>`); IndexedDB keeps metadata and the modified index.

let opfsDirPromise: Promise<FileSystemDirectoryHandle> | null = null;

const opfsDir = (): Promise<FileSystemDirectoryHandle> =>
  (opfsDirPromise ??= navigator.storage
    .getDirectory()
    .then((root) => root.getDirectoryHandle(OPFS_DIR, { create: true })));

const writeLocks = new Map<string, Promise<void>>();

function serializeWrite(id: string, task: () => Promise<void>): Promise<void> {
  const prev = writeLocks.get(id) ?? Promise.resolve();
  const next = prev.then(task, task);
  writeLocks.set(id, next);
  void next.finally(() => {
    if (writeLocks.get(id) === next) writeLocks.delete(id);
  });
  return next;
}

async function writeOpfsBytes(id: string, bytes: Uint8Array): Promise<void> {
  const dir = await opfsDir();
  await serializeWrite(id, async () => {
    const handle = await dir.getFileHandle(id, { create: true });
    const writable = await handle.createWritable();
    try {
      await writable.write(new Uint8Array(bytes));
    } finally {
      await writable.close();
    }
  });
}

async function readOpfsBytes(id: string): Promise<Uint8Array | null> {
  const dir = await opfsDir();
  try {
    const handle = await dir.getFileHandle(id);
    const file = await handle.getFile();
    return new Uint8Array(await file.arrayBuffer());
  } catch (error) {
    if (error instanceof DOMException && error.name === "NotFoundError") return null;
    throw error;
  }
}

async function removeOpfsBytes(id: string): Promise<void> {
  const dir = await opfsDir();
  await serializeWrite(id, async () => {
    try {
      await dir.removeEntry(id);
    } catch (error) {
      if (!(error instanceof DOMException && error.name === "NotFoundError")) throw error;
    }
  });
}

// Live file list: one snapshot for every subscriber, refreshed on writes here and in other tabs.

const channel = typeof BroadcastChannel === "undefined" ? null : new BroadcastChannel(DB_NAME);
const subscribers = new Set<() => void>();
let snapshot: FileMeta[] | null = null;
let generation = 0;

function refresh(): void {
  const mine = ++generation;
  void listFiles().then((list) => {
    if (mine !== generation) return;
    snapshot = list;
    subscribers.forEach((notify) => notify());
  });
}

function changed(id?: string): void {
  if (id) reads.delete(id);
  refresh();
  channel?.postMessage(id ?? null);
}

channel?.addEventListener("message", (event: MessageEvent<string | null>) => {
  if (event.data) reads.delete(event.data);
  refresh();
});

function subscribe(notify: () => void): () => void {
  subscribers.add(notify);
  if (subscribers.size === 1) refresh();
  return () => subscribers.delete(notify);
}

/** Every stored file, newest first; null until the first read lands. */
export function useFiles(): FileMeta[] | null {
  return useSyncExternalStore(subscribe, () => snapshot);
}

const reads = new Map<string, Promise<StoredFile | null>>();

/** One read per file id for `use()`; a write to the file drops it, so the next open reads again. */
export function fileResource(id: string): Promise<StoredFile | null> {
  let read = reads.get(id);
  if (!read) reads.set(id, (read = readFile(id)));
  return read;
}

const blobOf = (bytes: Uint8Array, kind: FileKind): Blob =>
  new Blob([bytes as BlobPart], { type: KINDS[kind].mime });

export async function listFiles(): Promise<FileMeta[]> {
  return (await (await db()).getAllFromIndex("files", "modified")).reverse();
}

export async function readFile(id: string): Promise<StoredFile | null> {
  const [meta, bytes] = await Promise.all([(await db()).get("files", id), readOpfsBytes(id)]);
  if (!meta || !bytes) return null;
  return { meta, bytes };
}

export async function createFile(
  name: string,
  kind: FileKind,
  bytes: Uint8Array,
  thumb?: Blob,
): Promise<FileMeta> {
  const now = Date.now();
  const meta: FileMeta = {
    id: crypto.randomUUID(),
    name,
    kind,
    size: bytes.byteLength,
    created: now,
    modified: now,
    ...(thumb ? { thumb } : {}),
  };
  await writeOpfsBytes(meta.id, bytes);
  await (await db()).add("files", meta);
  void persist();
  changed();
  return meta;
}

async function update(
  id: string,
  patch: (meta: FileMeta) => FileMeta,
  bytes?: Uint8Array,
): Promise<void> {
  const database = await db();
  const existing = await database.get("files", id);
  if (!existing) return;
  if (bytes) await writeOpfsBytes(id, bytes);
  const tx = database.transaction("files", "readwrite");
  const meta = await tx.store.get(id);
  if (meta) await tx.store.put(patch(meta));
  await tx.done;
  if (meta) changed(id);
}

export function writeFile(id: string, bytes: Uint8Array, thumb?: Blob | null): Promise<void> {
  return update(
    id,
    (meta) => ({
      ...meta,
      size: bytes.byteLength,
      modified: Date.now(),
      thumb: thumb ?? meta.thumb,
    }),
    bytes,
  );
}

export function writeThumb(id: string, thumb: Blob): Promise<void> {
  return update(id, (meta) => ({ ...meta, thumb }));
}

export function renameFile(id: string, name: string): Promise<void> {
  return update(id, (meta) => ({ ...meta, name: withExtension(name, meta.kind) }));
}

export async function removeFile(id: string): Promise<void> {
  await Promise.all([(await db()).delete("files", id), removeOpfsBytes(id)]);
  changed(id);
}

export async function removeFiles(ids: readonly string[]): Promise<void> {
  const tx = (await db()).transaction("files", "readwrite");
  await Promise.all([
    ...ids.flatMap((id) => [tx.store.delete(id), removeOpfsBytes(id)]),
    tx.done,
  ]);
  for (const id of ids) reads.delete(id);
  changed();
}

export async function duplicateFile(id: string): Promise<FileMeta | null> {
  const file = await readFile(id);
  if (!file) return null;
  const { name, kind, thumb } = file.meta;
  return createFile(
    uniqueName(`${stemOf(name)} copy`, kind, await listFiles()),
    kind,
    file.bytes,
    thumb,
  );
}

// Names

/** The next free Book1.xlsx, Document1.docx or Presentation1.pptx, as Office names a new file. */
export function newName(kind: FileKind, files: readonly FileMeta[]): string {
  const taken = new Set(files.map((f) => f.name.toLowerCase()));
  const { stem } = KINDS[kind];
  let n = 1;
  while (taken.has(`${stem}${n}.${kind}`.toLowerCase())) n++;
  return `${stem}${n}.${kind}`;
}

/** `name`, or `name 2`, `name 3`… when a file already has it. */
function uniqueName(name: string, kind: FileKind, files: readonly FileMeta[]): string {
  const taken = new Set(files.map((f) => f.name.toLowerCase()));
  const base = stemOf(name);
  let candidate = withExtension(base, kind);
  for (let n = 2; taken.has(candidate.toLowerCase()); n++) candidate = `${base} ${n}.${kind}`;
  return candidate;
}

// Storage

/** Asks the browser not to evict the files under storage pressure. */
export async function persist(): Promise<boolean> {
  if (!navigator.storage?.persist) return false;
  return (await navigator.storage.persisted()) || navigator.storage.persist();
}

const usages = new WeakMap<readonly FileMeta[], ReturnType<typeof usage>>();

/** The storage estimate for `use()`, read again whenever the file list changes. */
export function usageResource(files: readonly FileMeta[]): ReturnType<typeof usage> {
  let read = usages.get(files);
  if (!read) usages.set(files, (read = usage()));
  return read;
}

async function usage(): Promise<{ used: number; persisted: boolean } | null> {
  if (!navigator.storage?.estimate) return null;
  const [estimate, persisted] = await Promise.all([
    navigator.storage.estimate(),
    navigator.storage.persisted?.() ?? Promise.resolve(false),
  ]);
  return { used: estimate.usage ?? 0, persisted };
}

export async function downloadFile(id: string): Promise<void> {
  const file = await readFile(id);
  if (!file) return;
  const url = URL.createObjectURL(blobOf(file.bytes, file.meta.kind));
  Object.assign(document.createElement("a"), { href: url, download: file.meta.name }).click();
  setTimeout(() => URL.revokeObjectURL(url), 0);
}

export async function pickFiles(): Promise<File[]> {
  const input = Object.assign(document.createElement("input"), {
    type: "file",
    accept: ACCEPT,
    multiple: true,
  });
  return new Promise((resolve) => {
    input.onchange = () => resolve([...(input.files ?? [])]);
    input.oncancel = () => resolve([]);
    input.click();
  });
}

export async function importFiles(files: readonly File[]): Promise<FileMeta[]> {
  const made: FileMeta[] = [];
  for (const file of files) {
    const kind = kindOf(file.name);
    if (kind)
      made.push(await createFile(file.name, kind, new Uint8Array(await file.arrayBuffer())));
  }
  return made;
}
