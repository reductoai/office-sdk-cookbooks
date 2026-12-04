/**
 * A tab's link to the app about its file: the events socket (versions, activity, agent runs, a new
 * document) and the HTTP calls beside it. The document's own edits sync through the editor's
 * `connectDocserver` session, not here.
 */
import {
  SOCKET_PING,
  SOCKET_PING_MS,
  SOCKET_PONG,
  type FileKind,
  KIND_FORMAT,
  type LiveEvent,
  type LiveExecRun,
  type LiveInfo,
  type LiveServerMessage,
  type LiveVersion,
  SEQ_HEADER,
} from "../../../shared/protocol.ts";
import type { FileId } from "../../lib/format.ts";

export type LiveHandlers = {
  onHello(info: LiveInfo, events: LiveEvent[], others: { running: LiveExecRun[]; name: string }): void;
  onEvent(event: LiveEvent): void;
  onExecStart(run: LiveExecRun): void;
  onExecEnd(id: string): void;
  /** A new document replaced the live one (upload, blank, restore). */
  onDocument(version: number, reason: "upload" | "revert", author?: string): void;
  onVersion(version: number, author: string): void;
  /** The server stored the document as of `seq`. */
  onSettled(seq: number): void;
  onStatus(state: "connecting" | "open" | "closed"): void;
};

export type LiveDocument = {
  bytes: Uint8Array;
  version: number;
  name: string;
  kind: FileKind;
};

function kindOf(res: Response, name: string): FileKind {
  const type = res.headers.get("Content-Type") ?? "";
  const kinds = Object.keys(KIND_FORMAT) as FileKind[];
  return (
    kinds.find((kind) => type.startsWith(KIND_FORMAT[kind].type)) ??
    kinds.find((kind) => name.toLowerCase().endsWith(KIND_FORMAT[kind].ext)) ??
    "docx"
  );
}

/**
 * The socket's lifecycle. `waiting` is the backoff before the next try; `hidden` is a page in the
 * back-forward cache; `closed` is final.
 */
type Link =
  | { state: "idle" }
  | { state: "connecting"; socket: WebSocket }
  | { state: "open"; socket: WebSocket; pinger: ReturnType<typeof setInterval> }
  | { state: "waiting"; timer: ReturnType<typeof setTimeout> }
  | { state: "hidden" }
  | { state: "closed" };

export class LiveClient {
  private link: Link = { state: "idle" };
  private retry = 0;

  constructor(
    readonly id: FileId,
    private readonly handlers: LiveHandlers,
  ) {
    addEventListener("pagehide", this.leave);
    addEventListener("pageshow", this.back);
  }

  private url(route: string): string {
    return `/f/${this.id}/${route}`;
  }

  private fetch(route: string, init?: RequestInit): Promise<Response> {
    return fetch(this.url(route), init);
  }

  /** From idle, a backoff or a restored page; a live or closed link ignores it. */
  connect(): void {
    const { state } = this.link;
    if (state === "connecting" || state === "open" || state === "closed") return;
    this.release();
    this.handlers.onStatus("connecting");
    const url = new URL(`/f/${this.id}/ws`, location.href);
    url.protocol = url.protocol === "https:" ? "wss:" : "ws:";
    const socket = new WebSocket(url.toString());
    this.link = { state: "connecting", socket };
    socket.onopen = () => {
      if (!this.owns(socket)) return;
      this.link = { state: "open", socket, pinger: setInterval(() => socket.send(SOCKET_PING), SOCKET_PING_MS) };
      this.retry = 0;
      this.handlers.onStatus("open");
    };
    socket.onmessage = (event: MessageEvent<string>) => {
      if (event.data === SOCKET_PONG || !this.owns(socket)) return;
      this.receive(JSON.parse(event.data) as LiveServerMessage);
    };
    socket.onclose = () => {
      if (!this.owns(socket)) return;
      this.release();
      this.wait();
    };
    socket.onerror = () => socket.close();
  }

  /** A socket this link let go of must not deliver or reconnect. */
  private owns(socket: WebSocket): boolean {
    return (this.link.state === "connecting" || this.link.state === "open") && this.link.socket === socket;
  }

  /** Stops the current state's timers and returns its socket for the caller to close. */
  private release(): WebSocket | null {
    const link = this.link;
    if (link.state === "open") clearInterval(link.pinger);
    if (link.state === "waiting") clearTimeout(link.timer);
    this.link = { state: "idle" };
    return link.state === "connecting" || link.state === "open" ? link.socket : null;
  }

  private wait(): void {
    this.handlers.onStatus("closed");
    const delay = Math.min(30_000, 500 * 2 ** this.retry++);
    this.link = { state: "waiting", timer: setTimeout(() => this.connect(), delay) };
  }

  close(): void {
    const socket = this.release();
    this.link = { state: "closed" };
    removeEventListener("pagehide", this.leave);
    removeEventListener("pageshow", this.back);
    socket?.close();
  }

  // Close on purpose as the page goes, so the server need not wait for the socket to time out.
  private readonly leave = () => {
    if (this.link.state === "closed") return;
    const socket = this.release();
    this.link = { state: "hidden" };
    socket?.close(1000, "page hidden");
  };

  private readonly back = (event: PageTransitionEvent) => {
    if (event.persisted && this.link.state === "hidden") this.connect();
  };

  private receive(message: LiveServerMessage): void {
    switch (message.type) {
      case "hello":
        return this.handlers.onHello(message.info, message.events, { running: message.running, name: message.name });
      case "event":
        return this.handlers.onEvent(message.event);
      case "exec_start":
        return this.handlers.onExecStart(message);
      case "exec_end":
        return this.handlers.onExecEnd(message.id);
      case "document":
        return this.handlers.onDocument(message.version, message.reason, message.author);
      case "version":
        return this.handlers.onVersion(message.version, message.author);
      case "settled":
        return this.handlers.onSettled(message.seq);
    }
  }

  /** A short-lived docserver token for the editor's session; it asks again on each reconnect. */
  async token(): Promise<string> {
    const res = await this.fetch("token", { cache: "no-store" });
    const body = (await res.json().catch(() => ({}))) as { token?: string; error?: string };
    if (!res.ok || !body.token) throw new Error(body.error ?? `no access (${res.status})`);
    return body.token;
  }

  async versions(): Promise<LiveVersion[]> {
    const res = await this.fetch("versions", { cache: "no-store" });
    if (!res.ok) throw new Error(`versions unavailable (${res.status})`);
    return (await res.json()) as LiveVersion[];
  }

  /** Restore `version` as a new version; the object then broadcasts it like any write. */
  async revert(version: number): Promise<number> {
    const res = await this.fetch("revert", {
      method: "POST",
      body: JSON.stringify({ version }),
      headers: { "Content-Type": "application/json" },
    });
    const body = (await res.json().catch(() => ({}))) as { version?: number; error?: string };
    if (!res.ok) throw new Error(body.error ?? `restore failed (${res.status})`);
    return body.version!;
  }

  /** Store page 1 as drawn at change `seq`; a newer one already stored is not an error. */
  async thumb(bytes: Uint8Array, seq: number): Promise<void> {
    const res = await this.fetch("thumb", {
      method: "PUT",
      body: bytes as BodyInit,
      headers: { [SEQ_HEADER]: String(seq), "Content-Type": "application/octet-stream" },
    });
    if (!res.ok && res.status !== 409) throw new Error(`thumbnail not stored (${res.status})`);
  }

  /** Load a blank document as a new version; the object then broadcasts it like any write. */
  async blank(): Promise<number> {
    const res = await this.fetch("blank", { method: "POST" });
    const body = (await res.json().catch(() => ({}))) as { version?: number; error?: string };
    if (!res.ok) throw new Error(body.error ?? `blank document failed (${res.status})`);
    return body.version!;
  }

  /** A stored `version`, for a read-only preview; the live document comes through the editor's session. */
  async document(version: number): Promise<LiveDocument | null> {
    const res = await this.fetch(`document?version=${version}`, { cache: "no-store" });
    if (res.status === 404) return null;
    if (!res.ok) throw new Error(`document unavailable (${res.status})`);
    const held = Number(res.headers.get("X-Live-Version") ?? 0);
    const disposition = res.headers.get("Content-Disposition") ?? "";
    const name = /filename="([^"]*)"/.exec(disposition)?.[1] || "document.docx";
    const bytes = new Uint8Array(await res.arrayBuffer());
    return { bytes, version: held, name, kind: kindOf(res, name) };
  }
}
