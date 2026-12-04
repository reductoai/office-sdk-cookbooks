const THUMB_W = 480;
const THUMB_H = 300;

/**
 * The top-left `cropWidth` source px of `source`, scaled to a 16:10 WebP for the home page.
 * Wider than tall sources (slides) are letterboxed instead, so the whole slide shows.
 */
export function thumbnail(
  source: CanvasImageSource & { width: number; height: number },
  cropWidth = source.width,
  fit: "crop" | "contain" = "crop",
): Promise<Blob | null> {
  if (!source.width || !source.height) return Promise.resolve(null);
  const out = document.createElement("canvas");
  out.width = THUMB_W;
  out.height = THUMB_H;
  const ctx = out.getContext("2d");
  if (!ctx) return Promise.resolve(null);
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, THUMB_W, THUMB_H);
  if (fit === "contain") {
    const scale = Math.min(THUMB_W / source.width, THUMB_H / source.height);
    const w = source.width * scale;
    const h = source.height * scale;
    ctx.drawImage(source, (THUMB_W - w) / 2, (THUMB_H - h) / 2, w, h);
  } else {
    const sw = Math.min(source.width, cropWidth, (source.height * THUMB_W) / THUMB_H);
    ctx.drawImage(source, 0, 0, sw, (sw * THUMB_H) / THUMB_W, 0, 0, THUMB_W, THUMB_H);
  }
  return new Promise((resolve) => out.toBlob(resolve, "image/webp", 0.82));
}

export async function blobThumbnail(
  png: Blob,
  fit: "crop" | "contain" = "crop",
): Promise<Blob | null> {
  const bitmap = await createImageBitmap(png);
  try {
    return await thumbnail(bitmap, bitmap.width, fit);
  } finally {
    bitmap.close();
  }
}
