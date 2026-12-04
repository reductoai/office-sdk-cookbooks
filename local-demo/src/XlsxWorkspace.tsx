import "@reductoai/xlsx-editor/style.css";
import { useState } from "react";
import { type XlsxEditorModel, useProxy } from "@reductoai/xlsx-editor";
import { useXlsxEditor, XlsxEditor } from "@reductoai/xlsx-editor/react";
import { type SaveSource, useAutosave, useEditCount } from "./autosave.ts";
import { useFileActions } from "./chrome.tsx";
import { DockedShell } from "./DockedShell.tsx";
import { FUNCTIONS } from "./qr.ts";
import type { FileMeta } from "./store.ts";
import { useCanvasScheme } from "./theme.ts";
import { blobThumbnail } from "./thumb.ts";
import { XlsxToolbar } from "./XlsxToolbar.tsx";
import { portableFaceProvider, tableFaceProvider } from "@reductoai/xlsx/view";
import { aptosFaces } from "./aptos.ts";

const xlsxFonts = aptosFaces(portableFaceProvider, tableFaceProvider);

useProxy("/reducto");

/** Thumbnails paint light from the file, whatever the screen scheme. */
const THUMB_RANGE = "A1:J24";

function sourceOf(model: XlsxEditorModel): SaveSource {
  return {
    save: () => model.saveAsync(),
    thumbnail: async () => {
      const png = await model.view?.rangeImage(THUMB_RANGE, { scale: 1, gridlines: true });
      return png ? blobThumbnail(png) : null;
    },
  };
}

export default function XlsxWorkspace({ meta, bytes }: { meta: FileMeta; bytes: Uint8Array }) {
  const [model, setModel] = useState<XlsxEditorModel | null>(null);
  const [error, setError] = useState("");
  const dirty = useXlsxEditor(model, (m) => m?.dirty ?? false);
  const version = useXlsxEditor(model, (m) => m?.version ?? 0);
  const edits = useEditCount(version, model !== null, dirty);
  const source = model ? sourceOf(model) : null;
  const { status, flush } = useAutosave(meta.id, source, edits, Boolean(meta.thumb));
  const actions = useFileActions(meta, status, flush);
  const scheme = useCanvasScheme();

  return (
    <DockedShell
      actions={actions}
      error={error}
      bar={(place) => <XlsxToolbar model={model} {...place} />}
    >
      <XlsxEditor
        className="grid"
        toolbar={false}
        proxyUrl="/reducto"
        fontsUrl="/fonts"
        fonts={xlsxFonts}
        functions={FUNCTIONS}
        workbook={bytes}
        scheme={scheme}
        onReady={setModel}
        onError={(err) => setError(err.message)}
      />
    </DockedShell>
  );
}
