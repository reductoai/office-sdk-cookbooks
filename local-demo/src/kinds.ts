import { FileSpreadsheet, FileText, type LucideIcon, Presentation } from "lucide-react";

export type FileKind = "xlsx" | "docx" | "pptx";

export type KindInfo = {
  kind: FileKind;
  label: string;
  stem: string;
  mime: string;
  extensions: readonly string[];
  icon: LucideIcon;
};

export const KINDS: Record<FileKind, KindInfo> = {
  xlsx: {
    kind: "xlsx",
    label: "Sheets",
    stem: "Book",
    mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    extensions: [".xlsx", ".xlsm"],
    icon: FileSpreadsheet,
  },
  docx: {
    kind: "docx",
    label: "Docs",
    stem: "Document",
    mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    extensions: [".docx", ".docm"],
    icon: FileText,
  },
  pptx: {
    kind: "pptx",
    label: "Slides",
    stem: "Presentation",
    mime: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    extensions: [".pptx", ".pptm"],
    icon: Presentation,
  },
};

export const KIND_LIST = Object.values(KINDS);

export const ACCEPT = KIND_LIST.flatMap((k) => k.extensions).join(",");

const extensionOf = (name: string): string => /\.[^.]+$/.exec(name)?.[0].toLowerCase() ?? "";

export function kindOf(name: string): FileKind | null {
  const ext = extensionOf(name);
  return KIND_LIST.find((k) => k.extensions.includes(ext))?.kind ?? null;
}

export const stemOf = (name: string): string =>
  kindOf(name) ? name.slice(0, -extensionOf(name).length) : name;

/** The name with its kind's extension, keeping a macro-enabled one it already has. */
export function withExtension(name: string, kind: FileKind): string {
  const clean = name.trim() || "Untitled";
  return KINDS[kind].extensions.includes(extensionOf(clean)) ? clean : `${clean}.${kind}`;
}
