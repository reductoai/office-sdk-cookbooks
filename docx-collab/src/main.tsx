import "@fontsource-variable/geist";
import "@cookbooks/dock/styles.css";
import "@reductoai/docx-editor/style.css";
import { useEffect, useState, useSyncExternalStore } from "react";
import { createRoot } from "react-dom/client";
import { yjs } from "@reductoai/docx-editor/yjs";
import { DocxEditor, useObservable } from "@reductoai/docx-editor/react";
import type { DocxCollaborationSession, EditorModel } from "@reductoai/docx-editor";
import DocxWorker from "@reductoai/docx-editor/worker?worker";
import { DockedShell } from "@cookbooks/dock/DockedShell.tsx";
import { DocxToolbar } from "@cookbooks/dock/DocxToolbar.tsx";
import { useCanvasScheme } from "@cookbooks/dock/theme.ts";
import { Button } from "@ui-sdk/react/button";
import { Menu, MenuContent, MenuTrigger } from "@ui-sdk/react/menu";
import { ChevronDown, FileText, UserRoundPlus } from "lucide-react";
import { join } from "./session.ts";

const worker = () => new DocxWorker();

function App({ original, writer, provider, room }: Awaited<ReturnType<typeof join>>) {
  const [model, setModel] = useState<EditorModel | null>(null);
  const [session, setSession] = useState<DocxCollaborationSession | null>(null);
  const [error, setError] = useState("");
  const scheme = useCanvasScheme();
  useEffect(() => model?.setScheme(scheme), [model, scheme]);
  useEffect(() => room.subscribe("error", (e) => setError(e.message)), [room]);

  const state = useSyncExternalStore(
    (notify) => session?.subscribe(notify) ?? (() => {}),
    () => session?.state,
  );
  const people = useSyncExternalStore(
    (notify) => room.subscribe("others", notify),
    () => room.getOthers().length + 1,
  );
  const message = useObservable(model, (m) => m?.error || m?.licenseError || "");
  const status = state?.status === "live" ? `${people} online` : (state?.status ?? "connecting");

  return (
    <DockedShell
      actions={{
        kind: "docx",
        name: original.name,
        title: (settings) => (
          <>
            <Button
              render={<a href="./" target="_blank" rel="noopener" />}
              className="home-button"
              title="Open another editor"
              aria-label="Open another editor"
            >
              <UserRoundPlus aria-hidden="true" />
            </Button>
            <Menu>
              <MenuTrigger className="file" aria-label="Document settings">
                <FileText className="titlebar-mark" aria-hidden="true" />
                <span className="titlebar-name" role="status">
                  {writer.name} · {status}
                </span>
                <ChevronDown className="caret" aria-hidden="true" />
              </MenuTrigger>
              <MenuContent className="menu" side="bottom" align="start" sideOffset={10}>
                {settings}
              </MenuContent>
            </Menu>
          </>
        ),
      }}
      error={message || state?.error || error}
      bar={(place) => <DocxToolbar model={model} {...place} />}
    >
      <DocxEditor
        className="doc-editor"
        toolbar={null}
        proxyUrl="/reducto"
        fontsUrl="/"
        worker={worker}
        collaboration={yjs({ provider, original, writer })}
        onReady={setModel}
        onSession={setSession}
      />
    </DockedShell>
  );
}

const root = createRoot(document.getElementById("root")!);
join()
  .then((session) => {
    const { room } = session;
    root.render(<App {...session} />);
    // A browser can cache an entire page, including its open connection, on navigation.
    window.addEventListener("pagehide", room.disconnect);
    window.addEventListener("pageshow", room.connect);
    import.meta.hot?.dispose(() => {
      window.removeEventListener("pagehide", room.disconnect);
      window.removeEventListener("pageshow", room.connect);
      root.unmount();
      session.leave();
    });
  })
  .catch((error) => root.render(<p role="alert">{error.message}</p>));
