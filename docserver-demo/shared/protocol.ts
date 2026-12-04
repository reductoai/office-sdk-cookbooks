/** Types shared by the server and the web app. The web app imports types only. */

type LiveRender = { page: number; url: string };

export type LiveExecEvent = {
  type: "exec";
  seq: number;
  at: number;
  author: string;
  /** Document version after the call. */
  version: number;
  /** The writer's few words on what the call is for; absent when it gave none. */
  intent?: string;
  code: string;
  result: string;
  ok: boolean;
  documentChanged: boolean;
  dirtyBlocks?: number[];
  renders: LiveRender[];
  ms: number;
};

type LiveUploadEvent = {
  type: "upload";
  seq: number;
  at: number;
  author: string;
  version: number;
  name: string;
  size: number;
  /** The file started from a blank document rather than uploaded bytes. */
  blank?: boolean;
};

type LiveRevertEvent = {
  type: "revert";
  seq: number;
  at: number;
  author: string;
  /** The new version, a copy of `to`. */
  version: number;
  to: number;
};

export type LiveEvent = LiveExecEvent | LiveUploadEvent | LiveRevertEvent;

export type VersionKind = "upload" | "exec" | "edit" | "revert" | "blank";

/**
 * One row of `GET /versions`. A writer's burst of saves is one row: `version`
 * and `at` are its last save, `since` its first, `edits` how many it holds.
 */
export type LiveVersion = {
  version: number;
  author: string;
  at: number;
  kind?: VersionKind;
  since?: number;
  edits: number;
};

export type LiveInfo = {
  id: string;
  name: string | null;
  version: number;
  hasDocument: boolean;
  kind: FileKind;
  createdAt: number;
};

/** An exec the object has started and not yet logged. */
export type LiveExecRun = {
  id: string;
  code: string;
  at: number;
  author?: string;
  intent?: string;
};

/** Server -> browser, over the file's events socket. The document itself syncs through the editor's own connection. */
export type LiveServerMessage =
  | {
      type: "hello";
      info: LiveInfo;
      events: LiveEvent[];
      /** Agent calls in flight. */
      running: LiveExecRun[];
      /** What the file calls this tab's person. */
      name: string;
    }
  | { type: "event"; event: LiveEvent }
  | ({ type: "exec_start" } & LiveExecRun)
  | { type: "exec_end"; id: string }
  /** A new document (upload, blank, restore). Open sessions get it as a `replace` op; a tab with none starts one. */
  | { type: "document"; version: number; seq: number; reason: "upload" | "revert"; author?: string }
  /** A snapshot of the live document was stored as `version`. */
  | { type: "version"; version: number; author: string }
  /** The server stored the document as of `seq`; editing tabs redraw the thumbnail. */
  | { type: "settled"; seq: number };

/** A tab sends this on its socket every `SOCKET_PING_MS`; the runtime answers `SOCKET_PONG` itself. */
export const SOCKET_PING = "ping";
export const SOCKET_PONG = "pong";
export const SOCKET_PING_MS = 10_000;

/** The change a document snapshot reflects. */
export const SEQ_HEADER = "X-Live-Seq";

export const LIVE_ID_RE = /^[0-9a-f]{32}$/;

export type FileKind = "docx" | "pptx" | "xlsx";
export const FILE_KINDS: readonly FileKind[] = ["docx", "pptx", "xlsx"];

/** Kinds the server paints to PDF: documents and decks, not workbooks. */
export const exportsPdf = (kind: FileKind): kind is "docx" | "pptx" => kind !== "xlsx";

export const DEFAULT_NAME: Record<FileKind, string> = {
  docx: "Untitled document.docx",
  pptx: "Untitled presentation.pptx",
  xlsx: "Untitled workbook.xlsx",
};

export const KIND_FORMAT: Record<FileKind, { type: string; ext: string; app: string }> = {
  docx: {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ext: ".docx",
    app: "Word",
  },
  pptx: {
    type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ext: ".pptx",
    app: "PowerPoint",
  },
  xlsx: {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ext: ".xlsx",
    app: "Excel",
  },
};

export type FileRole = "view" | "edit" | "owner";
export type LinkAccess = "none" | "view" | "edit";
export const LINK_ACCESS: readonly LinkAccess[] = ["none", "view", "edit"];

export type FileView = {
  id: string;
  kind: FileKind;
  name: string;
  owner: string;
  linkAccess: LinkAccess;
  createdAt: number;
  updatedAt: number;
  role: FileRole;
  link: string;
  execUrl: string;
  documentUrl: string;
  pdfUrl: string;
  assetsUrl: string;
};

export type Me = {
  id: string;
  name: string;
};

export const NAME_MAX = 200;
export const VERSION_HEADER = "X-Live-Version";

const AGENT_NAME_MAX = 64;

/** A writer's name as given, trimmed; `null` when it is missing or unusable. */
export function writerName(value: unknown): string | null {
  if (typeof value !== "string") return null;
  const name = value.trim();
  if (!name || name.length > AGENT_NAME_MAX) return null;
  return /[\u0000-\u001f\u007f]/.test(name) ? null : name;
}
