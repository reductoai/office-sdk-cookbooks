/** The docx session's faces (portable + Aptos) and a transport that runs the session in our own worker with them. */
import type { EditorTransport } from "@reductoai/docx-editor/model";
import { createDefaultHost } from "@reductoai/docx-editor/model";
import { portableFaceProvider, tableFaceProvider } from "@reductoai/docx/browser";
import { aptosFaces } from "./aptos.ts";

export const PROXY_URL = "/reducto";

export const docxFonts = aptosFaces(portableFaceProvider, tableFaceProvider);

/** Page-side transport: the session runs in docx-worker.ts; in the page if the worker fails to start. */
export function docxTransport(spawn: () => Worker): EditorTransport {
  return {
    fonts: docxFonts,
    createHost: (bytes, name, onProgress) =>
      createDefaultHost(docxFonts, bytes, name, onProgress, { proxyUrl: PROXY_URL }),
    spawnWorker: spawn,
  };
}
