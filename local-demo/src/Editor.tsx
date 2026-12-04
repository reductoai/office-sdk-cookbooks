import { type ComponentType, lazy, use } from "react";
import { House } from "lucide-react";
import { type FileKind, KINDS } from "./kinds.ts";
import { type FileMeta, fileResource, useFiles } from "./store.ts";

type WorkspaceProps = { meta: FileMeta; bytes: Uint8Array };

const WORKSPACES: Record<FileKind, ComponentType<WorkspaceProps>> = {
  xlsx: lazy(() => import("./XlsxWorkspace.tsx")),
  docx: lazy(() => import("./DocxWorkspace.tsx")),
  pptx: lazy(() => import("./PptxWorkspace.tsx")),
};

/** One stored file, open in the editor for its kind; remount it per file id, under a Suspense boundary. */
export function Editor({ id }: { id: string }) {
  const stored = use(fileResource(id));
  const files = useFiles();
  if (!stored) return <Missing />;
  const meta = files?.find((f) => f.id === id) ?? stored.meta;
  const Workspace = WORKSPACES[meta.kind];
  return <Workspace meta={meta} bytes={stored.bytes} />;
}

function Missing() {
  const Icon = KINDS.docx.icon;
  return (
    <div className="empty-page">
      <title>File not found</title>
      <Icon aria-hidden="true" />
      <h1>This file is not in this browser</h1>
      <p>It may have been deleted, or it was made in another browser or profile.</p>
      <a className="chip" href="#/">
        <House aria-hidden="true" />
        All files
      </a>
    </div>
  );
}
