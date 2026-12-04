/**
 * What the file page reads from an editor's `connectDocserver` session. Word, PowerPoint and Excel each
 * export their own; this is the part they share.
 */
import type { LiveOptions, LiveStatus } from "@reductoai/docx-editor";
import { peerColor } from "../../lib/people.ts";

export type { LiveOptions };

export type DocSessionState = {
  status: LiveStatus;
  seq: number;
  peers: { client: string; name: string }[];
  /** Newest first. */
  ops: { seq: number; type: "edit" | "exec" | "replace"; author: string; client?: string }[];
  readOnly: boolean;
  error: string;
};

export type DocSession = {
  readonly client: string;
  readonly state: DocSessionState;
  subscribe(fn: (state: DocSessionState) => void): () => void;
  close(): void;
};

/** The options every editor's session takes: the docserver behind this app's `/docs/*`, and a token per (re)connect. */
export function liveOptions(doc: string, token: () => Promise<string>, name: string): LiveOptions {
  return { url: location.origin, doc, token, ...(name ? { name } : {}), peerColor };
}
