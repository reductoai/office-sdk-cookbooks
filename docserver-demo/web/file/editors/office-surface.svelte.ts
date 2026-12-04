/**
 * A deck or a workbook in a live file: its editor model, the paint cache a deck needs, and the
 * editor's own docserver session. A reload opens new bytes in the same models, so the view and
 * the user's place survive it.
 */
import { connectDocserver as connectDeck, type PptxEditorHandle } from "@reductoai/pptx-editor";
import { connectDocserver as connectGrid, type XlsxEditorHandle } from "@reductoai/xlsx-editor";
import { Workbook } from "@reductoai/xlsx";
import { render as renderSheet } from "@reductoai/xlsx/view";
import { defaultLayers, drawThumb } from "@reductoai/viewer/canvas-host";
import { PaintCache } from "@reductoai/pptx-editor";
import { gridEditor, mountDeck, mountGrid } from "./mount.ts";
import { KIND_FORMAT } from "../../../shared/protocol.ts";
import type { DocSession, LiveOptions } from "../live/session.ts";
import { THUMB_WIDTH } from "../thumbnail.ts";

/** The top-left block of a sheet, in points, that a workbook's thumbnail shows. */
const SHEET_BLOCK = { x: 0, y: 0, w: 640, h: 400 };

export type OfficeKind = "pptx" | "xlsx";
type PptxEditorModel = PptxEditorHandle["model"];
type XlsxEditorModel = XlsxEditorHandle["model"];

export class OfficeSurface {
  hasDoc = $state(false);
  error = $state<string | null>(null);
  readonly pptx: PptxEditorModel | null = null;
  readonly cache: PaintCache | null = null;
  readonly xlsx: XlsxEditorModel | null = null;
  /** The mounted editor's element; the pane adopts it. */
  readonly host: HTMLElement;
  readonly destroy: () => void;
  readonly #deck: PptxEditorHandle | null = null;
  readonly #grid: XlsxEditorHandle | null = null;

  constructor(readonly kind: OfficeKind) {
    if (kind === "pptx") {
      const deck = mountDeck();
      this.host = deck.host;
      this.destroy = () => deck.handle.destroy();
      this.cache = new PaintCache();
      this.pptx = deck.model;
      this.#deck = deck.handle;
    } else {
      const grid = mountGrid();
      this.host = grid.host;
      this.destroy = () => grid.handle.destroy();
      this.xlsx = grid.model;
      this.#grid = grid.handle;
    }
  }

  /** The live file: the editor loads the docserver's copy and syncs every edit both ways. `opened` runs after each load. */
  connect(options: LiveOptions, opened: () => void): DocSession {
    const deck = this.#deck;
    if (deck) {
      return connectDeck(
        {
          model: deck.model,
          open: async (bytes, name, served) => {
            await deck.open(bytes, name, served);
            this.loaded();
            opened();
          },
        },
        options,
      );
    }
    const grid = this.#grid!;
    return connectGrid(
      {
        model: grid.model,
        open: (workbook, view, served) => {
          const opened_ = grid.open(workbook, view, served);
          void gridEditor(grid.model).then(() => {
            this.loaded();
            opened();
          });
          return opened_;
        },
      },
      options,
    );
  }

  private loaded(): void {
    this.hasDoc = true;
    this.error = null;
  }

  /** A viewer or a stored version: selection, navigation and Copy work, edits do not. */
  setReadOnly(on: boolean): void {
    if (this.pptx) this.pptx.readOnly = on;
    else this.xlsx!.setReadOnly(on);
  }

  /** Opens `bytes`; false (with `error` set) when they do not open. */
  async open(bytes: Uint8Array, name: string): Promise<boolean> {
    try {
      if (this.pptx) {
        await this.pptx.open(bytes, name);
        if (!this.pptx.editor) throw new Error(this.pptx.error || "the deck did not open");
      } else {
        const grid = this.xlsx!;
        grid.open(Workbook.open(bytes));
        await grid.whenLicensed();
        await gridEditor(grid);
      }
      this.loaded();
      return true;
    } catch (error) {
      this.error = error instanceof Error ? error.message : String(error);
      return false;
    }
  }

  /** Slide 1, or the top-left of the workbook's active sheet. */
  async thumbnail(): Promise<HTMLCanvasElement | null> {
    const canvas = document.createElement("canvas");
    if (this.pptx) {
      const ir = this.pptx.view?.ir;
      const page = ir?.pages[0];
      if (!ir || !page || !this.cache) return null;
      await this.cache.prepare(ir, [page]);
      drawThumb(
        canvas,
        page,
        this.cache.images,
        { ...defaultLayers(), selectable: false },
        { fitWidth: THUMB_WIDTH, oversample: 1 },
      );
      return canvas;
    }
    const layout = this.xlsx?.view?.layout;
    if (!layout?.sheets.length) return null;
    const active = layout.activeSheetIndex ?? 0;
    renderSheet(canvas, layout.sheet(active < layout.sheets.length ? active : 0), layout, {
      viewport: SHEET_BLOCK,
      scale: THUMB_WIDTH / SHEET_BLOCK.w,
      renderHeaders: false,
      chartLayers: false,
    });
    return canvas;
  }

  /** The live copy's bytes for a download. */
  async bytes(): Promise<Uint8Array | null> {
    return this.pptx ? this.pptx.save() : this.xlsx!.save();
  }

  get format(): (typeof KIND_FORMAT)[OfficeKind] {
    return KIND_FORMAT[this.kind];
  }
}
