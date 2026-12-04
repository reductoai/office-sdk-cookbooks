import "@reductoai/pptx-editor/style.css";
import { useRef, useState } from "react";
import type { PptxEditorModel } from "@reductoai/pptx-editor";
import { PptxEditor, usePptxEditor } from "@reductoai/pptx-editor/react";
import { type SaveSource, useAutosave, useEditCount } from "./autosave.ts";
import { useFileActions } from "./chrome.tsx";
import { DockedShell } from "./DockedShell.tsx";
import { PptxToolbar } from "./PptxToolbar.tsx";
import { portableFaceProvider, tableFaceProvider } from "@reductoai/pptx/browser";
import { aptosFaces } from "./aptos.ts";
import type { FileMeta } from "./store.ts";
import { thumbnail } from "./thumb.ts";

type View = NonNullable<PptxEditorModel["view"]>;
type Deck = { pages: readonly unknown[]; text: string };

const pptxFonts = aptosFaces(portableFaceProvider, tableFaceProvider);

const deckOf = (view: View): Deck => ({
  pages: view.ir.pages,
  text: JSON.stringify([view.notes, view.comments, view.sections, view.slides.length]),
});

/** A page is replaced only when its slide changes, so page identity tells an edit from a selection. */
const sameDeck = (a: Deck, b: Deck): boolean =>
  a.text === b.text &&
  a.pages.length === b.pages.length &&
  a.pages.every((page, i) => page === b.pages[i]);

/** The deck as last changed: a new object on each edit, the same one across selection and slide moves. */
function useDeck(view: View | null): Deck | null {
  const [deck, setDeck] = useState<Deck | null>(null);
  if (view) {
    const next = deckOf(view);
    if (!deck || !sameDeck(deck, next)) {
      setDeck(next);
      return next;
    }
  }
  return deck;
}

/** The biggest canvas in the editor: the slide on the stage. */
function stageCanvas(root: HTMLElement | null): HTMLCanvasElement | null {
  let best: HTMLCanvasElement | null = null;
  for (const canvas of root?.querySelectorAll("canvas") ?? []) {
    if (!best || canvas.width * canvas.height > best.width * best.height) best = canvas;
  }
  return best;
}

export default function PptxWorkspace({ meta, bytes }: { meta: FileMeta; bytes: Uint8Array }) {
  const [model, setModel] = useState<PptxEditorModel | null>(null);
  const [error, setError] = useState("");
  const [laidOut, setLaidOut] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  const view = usePptxEditor(model, (m) => m?.view ?? null);
  const modelError = usePptxEditor(model, (m) => m?.error || m?.licenseError || "");
  const deck = useDeck(view);
  const edits = useEditCount(deck, laidOut && deck !== null);

  const ready = (next: PptxEditorModel): void => {
    setModel(next);
    void next.laidOut().then(() => setLaidOut(true));
  };

  const source: SaveSource | null =
    model && laidOut
      ? {
          save: () => model.save(),
          thumbnail: async () => {
            const canvas = stageCanvas(root.current);
            return canvas ? thumbnail(canvas, canvas.width, "contain") : null;
          },
        }
      : null;
  const { status, flush } = useAutosave(meta.id, source, edits, Boolean(meta.thumb));
  const actions = useFileActions(meta, status, flush);

  return (
    <DockedShell
      actions={actions}
      error={error || modelError}
      bar={(place) => <PptxToolbar model={model} {...place} />}
    >
      <div ref={root} className="doc-editor">
        <PptxEditor
          className="doc-editor-fill"
          proxyUrl="/reducto"
          fontsUrl="/fonts"
          fonts={pptxFonts}
          toolbar={false}
          deck={bytes}
          name={meta.name}
          onReady={ready}
          onError={(err) => setError(err.message)}
        />
      </div>
    </DockedShell>
  );
}
