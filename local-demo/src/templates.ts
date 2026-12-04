import type { FileKind } from "./kinds.ts";

export type Template = {
  id: string;
  kind: FileKind;
  label: string;
  bytes: () => Promise<Uint8Array>;
};

const BLANKS: Record<FileKind, Template> = {
  docx: {
    id: "docx",
    kind: "docx",
    label: "Blank document",
    bytes: async () => (await import("@reductoai/docx/blank")).blankDocumentBytes(),
  },
  xlsx: {
    id: "xlsx",
    kind: "xlsx",
    label: "Blank workbook",
    bytes: async () => (await import("@reductoai/xlsx/blank")).blankWorkbookBytes(),
  },
  pptx: {
    id: "pptx",
    kind: "pptx",
    label: "Blank presentation",
    bytes: async () => (await import("@reductoai/pptx/blank")).blankPresentationBytes(),
  },
};

export const TEMPLATES: readonly Template[] = [BLANKS.docx, BLANKS.xlsx, BLANKS.pptx];
