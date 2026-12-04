/** The docx session worker: the stock one, but with Aptos in its faces (the stock worker only knows the portable fonts). */
import { createDefaultHost, serveEditorHost } from "@reductoai/docx-editor/model";
import { docxFonts, PROXY_URL } from "./docx-fonts.ts";

serveEditorHost({
  fonts: docxFonts,
  createHost: (bytes, name, onProgress) =>
    createDefaultHost(docxFonts, bytes, name, onProgress, { proxyUrl: PROXY_URL }),
});
