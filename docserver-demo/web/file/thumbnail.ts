/**
 * The home page's picture of a file: page 1, drawn by the tab that already has it laid
 * out, sent only when it looks different from the one the file holds.
 */
import { sha256Hex } from "../../shared/hash.ts";

/** Pixels across: the home page's card at 2x. */
export const THUMB_WIDTH = 480;
const THUMB_QUALITY = 0.8;

type ThumbCanvas = HTMLCanvasElement | OffscreenCanvas;

async function encodeThumb(canvas: ThumbCanvas): Promise<Uint8Array> {
  const blob =
    "convertToBlob" in canvas
      ? await canvas.convertToBlob({ type: "image/webp", quality: THUMB_QUALITY })
      : await new Promise<Blob | null>((resolve) =>
          canvas.toBlob(resolve, "image/webp", THUMB_QUALITY),
        );
  if (!blob) throw new Error("thumbnail did not encode");
  return new Uint8Array(await blob.arrayBuffer());
}

/** Scales a painted image to the thumbnail width. */
export async function scaledCanvas(image: Blob): Promise<HTMLCanvasElement> {
  const bitmap = await createImageBitmap(image);
  const canvas = document.createElement("canvas");
  canvas.width = THUMB_WIDTH;
  canvas.height = Math.max(1, Math.round((bitmap.height * THUMB_WIDTH) / bitmap.width));
  canvas.getContext("2d")!.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
  bitmap.close();
  return canvas;
}

export type ThumbHost = {
  draw(): Promise<ThumbCanvas | null>;
  put(bytes: Uint8Array, seq: number): Promise<void>;
};

/** `drawing` holds the newest seq asked for while it runs; that one draws next. */
type Draw = { kind: "idle" } | { kind: "drawing"; next: number | null };

/** One draw at a time; a request made during one runs once it ends, with the latest seq. */
export class ThumbPublisher {
  /** The hash of the last thumbnail this tab stored. */
  private known: string | null = null;
  private draw: Draw = { kind: "idle" };

  constructor(private readonly host: ThumbHost) {}

  async publish(seq: number): Promise<void> {
    if (this.draw.kind === "drawing") {
      this.draw = { kind: "drawing", next: Math.max(seq, this.draw.next ?? seq) };
      return;
    }
    let next: number | null = seq;
    try {
      while (next !== null) {
        this.draw = { kind: "drawing", next: null };
        await this.once(next);
        next = this.draw.kind === "drawing" ? this.draw.next : null;
      }
    } finally {
      this.draw = { kind: "idle" };
    }
  }

  private async once(seq: number): Promise<void> {
    const canvas = await this.host.draw();
    if (!canvas) return;
    const bytes = await encodeThumb(canvas);
    const hash = await sha256Hex(bytes);
    if (hash === this.known) return;
    await this.host.put(bytes, seq);
    this.known = hash;
  }
}
