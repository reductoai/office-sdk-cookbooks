import "@reductoai/docx-editor/style.css";
import { useEffect, useState } from "react";
import type { EditorModel } from "@reductoai/docx-editor";
import { DocxEditor, useObservable } from "@reductoai/docx-editor/react";
import { type SaveSource, useAutosave, useEditCount } from "./autosave.ts";
import { useFileActions } from "./chrome.tsx";
import { DockedShell } from "./DockedShell.tsx";
import DocxWorker from "./docx-worker.ts?worker";
import { docxFonts, docxTransport, PROXY_URL } from "./docx-fonts.ts";
import { DocxToolbar } from "./DocxToolbar.tsx";
import type { FileMeta } from "./store.ts";
import { useCanvasScheme } from "./theme.ts";
import { blobThumbnail } from "./thumb.ts";

const transport = docxTransport(() => new DocxWorker());

function sourceOf(model: EditorModel): SaveSource {
  return {
    save: () => model.saveBytes(),
    thumbnail: async () => {
      const [first] = await model.toPng({ pages: [1], scale: 0.75 });
      return first ? blobThumbnail(first.png) : null;
    },
  };
}

export default function DocxWorkspace({ meta, bytes }: { meta: FileMeta; bytes: Uint8Array }) {
  const [model, setModel] = useState<EditorModel | null>(null);
  const [document] = useState(() => ({ bytes, name: meta.name }));
  const live = useObservable(model, (m) => ({
    ir: m?.ir ?? null,
    ready: Boolean(m?.ir) && !m?.opening && !m?.previewing,
    error: m?.error ?? m?.licenseError ?? "",
  }));
  const edits = useEditCount(live.ir, live.ready);
  const source = model && live.ready ? sourceOf(model) : null;
  const { status, flush } = useAutosave(meta.id, source, edits, Boolean(meta.thumb));
  const actions = useFileActions(meta, status, flush);
  const scheme = useCanvasScheme();

  useEffect(() => model?.setScheme(scheme), [model, scheme]);

  return (
    <DockedShell
      actions={actions}
      error={live.error}
      bar={(place) => <DocxToolbar model={model} {...place} />}
    >
      <DocxEditor
        className="doc-editor"
        toolbar={null}
        proxyUrl={PROXY_URL}
        transport={transport}
        fonts={docxFonts}
        document={document}
        onReady={setModel}
      />
    </DockedShell>
  );
}
