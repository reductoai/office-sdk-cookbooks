import { defineFunction, PictureValue } from "@reductoai/xlsx";
import { encode } from "uqr";

/** A QR code as PNG bytes, 8 pixels to a module. */
function qrPng(text: string): Uint8Array {
  const { data, size } = encode(text, { ecc: "M", border: 2 });
  const canvas = document.createElement("canvas");
  canvas.width = canvas.height = size * 8;
  const ctx = canvas.getContext("2d")!;
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.fillStyle = "#000000";
  data.forEach((row, y) => row.forEach((dark, x) => dark && ctx.fillRect(x * 8, y * 8, 8, 8)));
  const base64 = canvas.toDataURL("image/png").split(",")[1]!;
  return Uint8Array.from(atob(base64), (ch) => ch.charCodeAt(0));
}

export const QR = defineFunction({
  name: "ACME.QR",
  description: "Makes a QR code of the text, as a picture in the cell.",
  example: '=ACME.QR("https://reducto.ai")',
  helpUrl: "https://docs.reducto.ai",
  args: [{ name: "text", description: "What the code holds, such as a URL" }],
  compute: ([text]) => new PictureValue(qrPng(String(text ?? "")), `QR code: ${text}`),
});

export const FUNCTIONS = [QR];
