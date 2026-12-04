import type { FileKind, FileView } from "../../shared/protocol.ts";
import { uploadFile, uploadKind } from "../lib/api.ts";

export const UPLOAD_ACCEPT = [".docx", ".doc", ".pdf", ".pptx", ".xlsx"];
export const UPLOAD_MAX = 10;
const PARALLEL = 3;

type UploadState = "queued" | "sending" | "processing" | "done" | "failed";

/** The only moves an upload makes; a failed one goes back to the queue on retry. */
const MOVES: Record<UploadState, readonly UploadState[]> = {
  queued: ["sending", "failed"],
  sending: ["processing", "done", "failed"],
  processing: ["done", "failed"],
  done: [],
  failed: ["queued"],
};

const IN_FLIGHT: ReadonlySet<UploadState> = new Set(["sending", "processing"]);

export type Upload = {
  key: number;
  name: string;
  kind: FileKind;
  state: UploadState;
  sent: number;
  error?: string;
  file?: FileView;
  source?: File;
};

const accepted = (name: string) => UPLOAD_ACCEPT.some((ext) => name.toLowerCase().endsWith(ext));

/** The home page's upload queue: a few files at a time, each with its own progress. */
export class UploadQueue {
  items = $state<Upload[]>([]);
  #next = 0;

  constructor(
    private readonly onUploaded: (file: FileView) => void,
    private readonly onSettled: (lone: FileView | null) => void,
  ) {}

  get active(): number {
    return this.items.filter(
      (each) => each.state === "queued" || each.state === "sending" || each.state === "processing",
    ).length;
  }

  get failed(): number {
    return this.items.filter((each) => each.state === "failed").length;
  }

  get done(): number {
    return this.items.filter((each) => each.state === "done").length;
  }

  /** Share of the bytes in this batch that have gone out, 0 to 1. */
  get progress(): number {
    const live = this.items.filter((each) => each.state !== "failed");
    if (live.length === 0) return 1;
    return (
      live.reduce((sum, each) => sum + (each.state === "done" ? 1 : each.sent), 0) / live.length
    );
  }

  add(picked: File[]): void {
    let room = UPLOAD_MAX;
    for (const source of picked) {
      const item: Upload = {
        key: this.#next++,
        name: source.name,
        kind: uploadKind(source.name),
        state: "queued",
        sent: 0,
        source,
      };
      if (!accepted(source.name))
        Object.assign(item, {
          state: "failed",
          error: "Not a .docx, .doc, .pdf, .pptx or .xlsx file",
          source: undefined,
        });
      else if (room-- <= 0)
        Object.assign(item, {
          state: "failed",
          error: `Over the limit of ${UPLOAD_MAX} files at a time`,
          source: undefined,
        });
      this.items.push(item);
    }
    this.#pump();
  }

  retry(key: number): void {
    const item = this.#find(key);
    if (!item?.source) return;
    if (this.#move(key, "queued", { sent: 0, error: undefined })) this.#pump();
  }

  clear(): void {
    this.items = this.items.filter((each) => each.state !== "done" && each.state !== "failed");
  }

  #find(key: number): Upload | undefined {
    return this.items.find((each) => each.key === key);
  }

  /** Moves the upload to `to` when `MOVES` allows it; false when it does not. */
  #move(key: number, to: UploadState, patch: Partial<Upload> = {}): boolean {
    const item = this.#find(key);
    if (!item || !MOVES[item.state].includes(to)) return false;
    Object.assign(item, patch, { state: to });
    return true;
  }

  #pump(): void {
    while (this.items.filter((each) => IN_FLIGHT.has(each.state)).length < PARALLEL) {
      const item = this.items.find((each) => each.state === "queued");
      if (!item) break;
      void this.#send(item.key).finally(() => {
        this.#pump();
        if (this.active === 0) this.#settle();
      });
    }
  }

  async #send(key: number): Promise<void> {
    const source = this.#find(key)?.source;
    if (!source) {
      this.#move(key, "failed", { error: "The file is no longer available" });
      return;
    }
    this.#move(key, "sending");
    try {
      const file = await uploadFile(source, (sent) => {
        const live = this.#find(key);
        if (!live || !IN_FLIGHT.has(live.state)) return;
        live.sent = sent;
        if (sent >= 1) this.#move(key, "processing");
      });
      this.#move(key, "done", { sent: 1, file, source: undefined });
      this.onUploaded(file);
    } catch (cause) {
      this.#move(key, "failed", { error: cause instanceof Error ? cause.message : String(cause) });
    }
  }

  /** One file dropped on its own opens at once, as the single-file upload always did. */
  #settle(): void {
    const lone =
      this.items.length === 1 && this.items[0].state === "done"
        ? (this.items[0].file ?? null)
        : null;
    this.onSettled(lone);
  }
}
