/**
 * The three published editors, mounted into elements the panes adopt later, so a tab holds its model
 * from the first line. Assets come from the bundle's origin.
 */
import { type DocxEditorHandle, type EditorModel, mountDocxEditor, PALETTE_ON_MOD_K } from "@reductoai/docx-editor";
import docxWorkerUrl from "@reductoai/docx-editor/worker?worker&url";
import docxEngineUrl from "@reductoai/docx/engine.wasm?url";
import pptxEngineUrl from "@reductoai/pptx/engine.wasm?url";
import { mountPptxEditor, type PptxEditorHandle, watch as watchDeck } from "@reductoai/pptx-editor";
import { mountXlsxEditor, type XlsxEditorHandle, watch as watchGrid } from "@reductoai/xlsx-editor";
import { spawnModuleWorker } from "./module-worker.ts";
import { observed } from "./observe.ts";
import { theme } from "../../lib/theme.svelte.ts";

const ORIGIN = new URL(import.meta.url).origin;
const FONTS_URL = ORIGIN + "/fonts";
const PROXY_URL = ORIGIN + "/reducto";
const absolute = (url: string) => new URL(url, import.meta.url).href;

function detached(className: string): HTMLDivElement {
  const host = document.createElement("div");
  host.className = className;
  return host;
}

export type DocxMount = { host: HTMLElement; handle: DocxEditorHandle; model: EditorModel; destroy(): void };

export function mountDocx(): DocxMount {
  const host = detached("docx-host");
  const handle = mountDocxEditor(host, {
    worker: () => spawnModuleWorker(absolute(docxWorkerUrl)),
    fontsUrl: FONTS_URL,
    wasmUrl: absolute(docxEngineUrl),
    proxyUrl: PROXY_URL,
    keybindings: { overrides: [PALETTE_ON_MOD_K] },
    slots: { empty: null, toolbar: null },
  });
  handle.model.setScheme(theme.canvas);
  const model = observed(handle.model, (changed) => handle.model.subscribe(changed));
  return { host, handle, model, destroy: () => handle.destroy() };
}

export type DeckMount = { host: HTMLElement; handle: PptxEditorHandle; model: PptxEditorHandle["model"] };

export function mountDeck(): DeckMount {
  const host = detached("office-host");
  const handle = mountPptxEditor(host, {
    fontsUrl: FONTS_URL,
    wasmUrl: absolute(pptxEngineUrl),
    proxyUrl: PROXY_URL,
    toolbar: false,
    scheme: theme.canvas,
  });
  const raw = handle.model;
  const model = observed(raw, (changed) =>
    watchDeck(() => [raw.view, raw.format, raw.editor, raw.readOnly, raw.error, raw.peers, raw.version], changed),
  );
  return { host, handle, model };
}

export type GridMount = { host: HTMLElement; handle: XlsxEditorHandle; model: XlsxEditorHandle["model"] };

export function mountGrid(): GridMount {
  const host = detached("office-host");
  const handle = mountXlsxEditor(host, {
    fontsUrl: FONTS_URL,
    proxyUrl: PROXY_URL,
    toolbar: false,
  });
  const raw = handle.model;
  const model = observed(raw, (changed) =>
    watchGrid(
      () => [raw.selection, raw.view, raw.format, raw.editor, raw.readOnly, raw.canUndo, raw.canRedo, raw.filtered, raw.gridlines],
      changed,
    ),
  );
  return { host, handle, model };
}

/** The grid's editor, which appears once the workbook has opened over the attached, licensed grid. */
export function gridEditor(model: XlsxEditorHandle["model"]): Promise<NonNullable<XlsxEditorHandle["model"]["editor"]>> {
  return new Promise((resolve) => {
    if (model.editor) return resolve(model.editor);
    const stop = watchGrid(
      () => model.editor,
      () => {
        if (!model.editor) return;
        stop();
        resolve(model.editor);
      },
    );
  });
}
