import { FileSpreadsheet, FileText, type LucideIcon, Presentation } from "@lucide/svelte";
import type { FileKind } from "../../shared/protocol.ts";

export const KIND_ICON: Record<FileKind, LucideIcon> = {
  docx: FileText,
  xlsx: FileSpreadsheet,
  pptx: Presentation,
};

export const KIND_LABEL: Record<FileKind, string> = {
  docx: "Document",
  xlsx: "Workbook",
  pptx: "Presentation",
};
