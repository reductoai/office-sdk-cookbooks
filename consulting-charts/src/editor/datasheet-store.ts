const DIR = "consulting-charts-workbooks";
const KEEP_MS = 30 * 24 * 60 * 60 * 1000;

let opening: Promise<FileSystemDirectoryHandle> | null = null;

function dir(): Promise<FileSystemDirectoryHandle> {
  opening ??= navigator.storage
    .getDirectory()
    .then((root) => root.getDirectoryHandle(DIR, { create: true }));
  return opening;
}

const fileName = (id: string) => `${encodeURIComponent(id)}.xlsx`;

/** A chart's `.xlsx` bytes from before decks carried the workbook, or null when this browser has none. */
export async function readWorkbook(id: string): Promise<Uint8Array | null> {
  const handle = await (await dir()).getFileHandle(fileName(id)).catch(() => null);
  if (!handle) return null;
  return new Uint8Array(await (await handle.getFile()).arrayBuffer());
}

/** Drops workbooks no chart has written for 30 days; decks are not stored, so ids cannot be traced. */
export async function pruneWorkbooks(): Promise<void> {
  const folder = await dir();
  const cutoff = Date.now() - KEEP_MS;
  for await (const [name, handle] of folder.entries()) {
    if (handle.kind !== "file") continue;
    const file = await (handle as FileSystemFileHandle).getFile();
    if (file.lastModified < cutoff) await folder.removeEntry(name);
  }
}
