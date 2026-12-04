<script lang="ts">
  import { onMount, untrack } from "svelte";
  import { fly } from "svelte/transition";
  import { CircleAlert, Crosshair, Eye, PanelRight, Users, X } from "@lucide/svelte";
  import {
    connectDocserver as connectWord,
    downloadBytes,
    downloadDocx,
    downloadPdf,
    type EditorModel,
  } from "@reductoai/docx-editor";
  import FileTitle, { type ExportItem } from "./chrome/FileTitle.svelte";
  import SidePane from "../ui/SidePane.svelte";
  import DockedShell from "./DockedShell.svelte";
  import DocxToolbar from "./toolbars/DocxToolbar.svelte";
  import PptxToolbar from "./toolbars/PptxToolbar.svelte";
  import XlsxToolbar from "./toolbars/XlsxToolbar.svelte";
  import { theme } from "../lib/theme.svelte.ts";
  import DocxPane from "./editors/DocxPane.svelte";
  import { loadPrefs } from "../lib/prefs.ts";
  import { mountDocx } from "./editors/mount.ts";
  import {
    type FileKind,
    type FileView,
    KIND_FORMAT,
    type LiveEvent,
    type LiveInfo,
    type LiveVersion,
  } from "../../shared/protocol.ts";
  import { fileOf, updateFile } from "../lib/api.ts";
  import ShareDialog from "./ShareDialog.svelte";
  import { activityGroups, type RunningExec } from "./activity/activity.ts";
  import { fileIdFromLocation, sinceLastVisit, versionLabel } from "../lib/format.ts";
  import ActivityLog from "./activity/ActivityLog.svelte";
  import HistoryPanel from "./activity/HistoryPanel.svelte";
  import { LiveClient } from "./live/live-client.ts";
  import { type DocSession, type DocSessionState, liveOptions } from "./live/session.ts";
  import { peerColor } from "../lib/people.ts";
  import Presence from "./Presence.svelte";
  import { scaledCanvas, ThumbPublisher } from "./thumbnail.ts";
  import type { OfficeSurface } from "./editors/office-surface.svelte.ts";

  const props: {
    /** The directory row the page that opened this tab already holds; refreshed without waiting on it. */
    opened?: FileView;
  } = $props();
  /** Fixed at mount: one tab follows one file. */
  const fileId = fileIdFromLocation(location);
  const opened = untrack(() => props.opened);
  const save = downloadBytes;

  const prefs = loadPrefs();
  const SEEN_KEY = `office:seen:${fileId}`;

  function readSeen(): number | null {
    try {
      const value = Number(localStorage.getItem(SEEN_KEY));
      return Number.isInteger(value) && value > 0 ? value : null;
    } catch {
      return null;
    }
  }

  /** The live version this tab last showed; the next visit offers the changes after it. */
  function markSeen(next: number): void {
    try {
      if (next > 0) localStorage.setItem(SEEN_KEY, String(next));
    } catch {
      // Private mode or a full store: the next visit just offers nothing.
    }
  }

  /** Read before the first reload marks the live version seen. */
  const seenAtOpen = readSeen();

  /* The tab is a replica in a shared file. The editor's own docserver session (`connectDocserver`)
     sends every local edit and merges every other writer's (another tab, an agent's exec) as it is
     sequenced. The app's events socket brings the rest: versions, activity, agent runs. */
  const docx = mountDocx();
  const model = docx.model;
  if (import.meta.env.DEV) (window as unknown as { editor: EditorModel }).editor = model;

  let events = $state<LiveEvent[]>([]);
  let running = $state<RunningExec[]>([]);
  let editor = $state<DocxPane>();
  let info = $state<LiveInfo | null>(null);
  /** The events socket's state; while a session is open, the document's link is what shows. */
  let eventsLink = $state<"connecting" | "open" | "closed">("connecting");
  /** An agent's exec is running; the exec list is the one source of it. */
  const busy = $derived(running.length > 0);
  /** The document gets the whole page until the user opens the pane. */
  let chatHidden = $state(true);
  let status = $state("");
  /** What the file calls this tab, and who else has it open. */
  let myName = $state("");
  let peers = $state<{ name: string; color: string }[]>([]);
  /** Tabs in the file's live session, this one included. */
  let viewerCount = $state(0);
  type ToastAction = { label: string; run: () => void };
  let toast = $state<{ id: number; text: string; tone: "info" | "error"; action?: ToastAction } | null>(
    null,
  );
  let toastTimer: ReturnType<typeof setTimeout> | null = null;
  let versions = $state<LiveVersion[]>([]);

  /**
   * What the editor shows: the live document, or a stored version read-only. A preview
   * compares against `base`; `comparing` is set once its tracked changes are on screen.
   */
  type View =
    | { kind: "live" }
    | { kind: "preview"; version: number; base: number | undefined; comparing: number | null };
  let view = $state<View>({ kind: "live" });
  /** Counts view changes; an open begun under an older view drops its result. */
  let viewEpoch = 0;
  const previewing = $derived(view.kind === "preview" ? view.version : null);
  const comparing = $derived(view.kind === "preview" ? view.comparing : null);

  function show(next: View): void {
    view = next;
    viewEpoch++;
    syncReadOnly();
  }

  const stillLive = (epoch: number) => epoch === viewEpoch && view.kind === "live";
  /** What others wrote while this tab was away, fixed at the first history load of the visit. */
  let since = $state<ReturnType<typeof sinceLastVisit> | undefined>(undefined);
  let highlight = $state(true);
  /** A write this tab asked the file for and waits on; one at a time. */
  let pending = $state<"none" | "restoring" | "blanking">("none");
  const restoring = $derived(pending === "restoring");
  let sideTab = $state("activity");
  /** The directory row; null until it loads. */
  let file = $state<FileView | null>(null);
  let sharing = $state(false);
  const role = $derived(file?.role);
  const readOnly = $derived(role === "view");
  /** A phone: the file opens to read, fitted to the width, as Google Docs does on the mobile web. */
  const phoneQuery = window.matchMedia("(max-width: 640px)");
  let phone = $state(phoneQuery.matches);
  const viewOnly = $derived(readOnly || phone);

  /** Called wherever the role, the preview or the screen width changes. */
  function syncReadOnly(): void {
    model.readOnly = previewing !== null || viewOnly;
  }

  function fitPhone(): void {
    if (!phone) return;
    model.rulerVisible = false;
    model.setZoom("fit");
  }

  function phoneChanged(event: MediaQueryListEvent): void {
    phone = event.matches;
    fitPhone();
    syncReadOnly();
  }

  const stemOf = (name: string) => name.replace(/\.(docx|pptx|xlsx)$/i, "");
  const title = $derived(stemOf(file?.name ?? "Office"));
  const canRename = $derived(!!file && file.role !== "view");

  /** Shows the new name at once and puts the old one back if the rename fails. */
  async function renameTo(name: string, before: string, settle: () => Promise<string>) {
    const show = (next: string) => {
      if (model.name) model.name = next;
    };
    show(name);
    try {
      show(await settle());
    } catch (error) {
      show(before);
      notify(`Rename failed: ${error instanceof Error ? error.message : error}`, "error");
    }
  }

  async function rename(stem: string): Promise<void> {
    if (!stem || stem === title) return;
    const was = file;
    if (!was) return;
    const name = `${stem}${KIND_FORMAT[was.kind].ext}`;
    file = { ...was, name };
    await renameTo(name, was.name, async () => {
      try {
        file = await updateFile(was.id, { name });
        return file.name;
      } catch (error) {
        file = was;
        throw error;
      }
    });
  }

  /** A deck or workbook file; null for Word, which keeps `model`. Fixed by the first hello. */
  let office = $state.raw<OfficeSurface | null>(null);
  let OfficePane = $state.raw<typeof import("./editors/OfficePane.svelte").default | null>(null);
  /** Settles once the surface for the file's kind is loaded; a reload waits for it. */
  let kindReady: Promise<void> = Promise.resolve();
  const kind = $derived(office?.kind ?? "docx");
  const hasDoc = $derived(office ? office.hasDoc : model.ir !== null);
  const noun = $derived(kind === "pptx" ? "presentation" : kind === "xlsx" ? "workbook" : "document");

  /** The kind whose surface is loaded or loading; Word needs none. */
  let surface: { kind: FileKind; ready: Promise<void> } = { kind: "docx", ready: Promise.resolve() };

  /** One surface per kind, however many callers (early open, hello) ask at once. */
  function loadSurface(next: FileKind): Promise<void> {
    if (next === "docx" || next === surface.kind) return surface.ready;
    const ready = Promise.all([import("./editors/office-surface.svelte.ts"), import("./editors/OfficePane.svelte")]).then(
      ([module, pane]) => {
        OfficePane = pane.default;
        office = new module.OfficeSurface(next);
      },
    );
    surface = { kind: next, ready };
    return ready;
  }

  async function adoptKind(next: LiveInfo, name: string): Promise<void> {
    await loadSurface(next.kind);
    if (office?.pptx && name) office.pptx.author = { name };
  }

  /** Opens on the editor run one after another; one whose view has moved on by its turn is skipped. */
  let opens: Promise<unknown> = Promise.resolve();

  function openInTurn(epoch: number, bytes: Uint8Array, name: string, keepView: boolean): Promise<boolean> {
    const turn = opens.then(() => (epoch === viewEpoch ? openBytes(bytes, name, keepView) : false));
    opens = turn.catch(() => undefined);
    return turn;
  }

  /** Opens bytes in the surface for this file's kind; false once the error is shown. */
  async function openBytes(bytes: Uint8Array, name: string, keepView: boolean): Promise<boolean> {
    if (office) {
      if (await office.open(bytes, name)) return true;
      notify(office.error ?? `could not open the ${noun}`, "error");
      return false;
    }
    if (await model.open(bytes, name, { keepView })) return true;
    notify(model.error ?? "could not open the document", "error");
    return false;
  }

  async function downloadOffice(): Promise<void> {
    const surface = office;
    const bytes = await surface?.bytes();
    if (!surface || !bytes) return;
    const stem = (file?.name ?? surface.kind).replace(/\.(docx|pptx|xlsx)$/i, "");
    await save(bytes, `${stem}${surface.format.ext}`, surface.format.type);
  }
  /** A deck's PDF is painted on the server from the live copy, which already holds every synced edit. */
  async function downloadServerPdf(): Promise<void> {
    if (!fileId) return;
    const res = await fetch(`/f/${fileId}/pdf`);
    if (!res.ok) return notify(`PDF export failed (${res.status})`, "error");
    const stem = (file?.name ?? "presentation").replace(/\.pptx$/i, "");
    await save(new Uint8Array(await res.arrayBuffer()), `${stem}.pdf`, "application/pdf");
  }
  const exports: ExportItem[] = $derived(
    office
      ? [
          ...(office.kind === "pptx" && fileId
            ? [{ label: "PDF", ext: ".pdf", run: () => void downloadServerPdf() }]
            : []),
          { label: office.format.app, ext: office.format.ext, run: () => void downloadOffice() },
        ]
      : [
          { label: "PDF", ext: ".pdf", run: () => void downloadPdf(model, save) },
          { label: "Word document", ext: ".docx", run: () => void downloadDocx(model, save) },
        ],
  );
  const canShare = $derived(file?.role === "owner");
  const openShare = (): void => {
    sharing = true;
  };
  const groups = $derived(activityGroups(events, versions, running, kind));
  const viewers = $derived(viewerCount);
  const liveVersion = $derived(versions.at(-1)?.version ?? 0);
  const label = (n: number) => versionLabel(versions, n);
  /** A base inside the row it folded into reads as the last visit, not as that row. */
  const baseLabel = (n: number) => (since && n === since.base ? "your last visit" : label(n));
  const canBlank = $derived(!!fileId && !viewOnly && !busy && pending === "none" && view.kind === "live");
  /** Known empty, not merely still opening: the empty state offers a blank start only then. */
  const awaitingUpload = $derived(info !== null && !info.hasDocument && !hasDoc);

  function toggleChat(): void {
    chatHidden = !chatHidden;
  }

  function showHistory(): void {
    sideTab = "history";
    chatHidden = false;
  }

  const client = fileId
    ? new LiveClient(
      fileId,
      {
        onHello(next, initial, { running: runs, name }) {
          info = next;
          myName = name;
          kindReady = adoptKind(next, name);
          model.setRevisionAuthor(name);
          events = initial;
          running = [];
          for (const run of runs) startRun(run);
          refreshVersions();
          if (view.kind !== "live") return;
          if (!next.hasDocument && !hasDoc) status = "Waiting for the upload…";
          else void connectLive();
        },
        onEvent(event) {
          events = [...events, event];
          if (event.type !== "exec") return;
          const done = running.findIndex((run) => run.author === event.author);
          if (done >= 0) running = running.toSpliced(done, 1);
          if (!event.documentChanged || office) return;
          // The change lands through the model queue; point once it has relaid out.
          const blocks = event.dirtyBlocks ?? null;
          void model.collabSnapshot().then(() => editor?.pointEdits(blocks));
        },
        onExecStart: startRun,
        onExecEnd(id) {
          running = running.filter((run) => run.id !== id);
          editor?.turnEnded();
        },
        onDocument(_version, reason, author) {
          refreshVersions();
          // An open session sees the replace op itself; this starts one for a file that had no document.
          if (view.kind === "live" && !session) void connectLive({ reason, author });
        },
        onVersion(next) {
          refreshVersions();
          if (previewing === null) markSeen(next);
        },
        onSettled(seq) {
          if (session) publishThumb(Math.min(seq, session.state.seq));
        },
        onStatus(state) {
          eventsLink = state;
        },
      },
    )
    : null;

  /** Page 1 at the scale the home page's card shows it; the deck and grid draw their own. */
  async function drawThumb() {
    if (office) return office.thumbnail();
    if (!model.ir) return null;
    const [page] = await model.toPng({ pages: [1], scale: 0.6 });
    return page ? scaledCanvas(page.png) : null;
  }

  const thumbs = client
    ? new ThumbPublisher({ draw: drawThumb, put: (bytes, seq) => client.thumb(bytes, seq) })
    : null;

  function publishThumb(seq: number): void {
    if (readOnly || previewing !== null || !hasDoc) return;
    void thumbs?.publish(seq).catch((error: unknown) => console.debug("thumbnail", error));
  }

  /** Why the editor (re)loads the live document; `author` wrote the new bytes, when known. */
  type Reload = { reason: "hello" | "upload" | "revert"; author?: string | undefined };

  /** The editor's docserver session while the live document is on screen; none during a preview. */
  let session: DocSession | null = null;
  let sessionStatus = $state<DocSessionState["status"] | null>(null);
  /** Why the next load happens, for the status line. */
  let loading: Reload = { reason: "hello" };
  /** The newest op this tab has reported in the status line. */
  let reportedSeq = 0;
  let reportedError = "";
  const link = $derived(
    sessionStatus === null
      ? eventsLink
      : sessionStatus === "live"
        ? "open"
        : sessionStatus === "offline" || sessionStatus === "closed"
          ? "closed"
          : "connecting",
  );

  /** Start the editor's session: it loads the docserver's copy, then syncs edits both ways until closed. */
  async function connectLive(why: Reload = { reason: "hello" }): Promise<void> {
    if (!client || !fileId || session || view.kind !== "live") return;
    const epoch = viewEpoch;
    await kindReady;
    if (session || !stillLive(epoch)) return;
    loading = why;
    status = hasDoc ? "Updating…" : "Opening…";
    const options = liveOptions(fileId, () => client.token(), myName);
    const next: DocSession = office
      ? office.connect(options, loaded)
      : connectWord(
          {
            model: docx.handle.model,
            open: async (bytes, name, opts) => {
              await docx.handle.open(bytes, name, { ...opts, keepView: hasDoc });
              loaded();
            },
          },
          options,
        );
    session = next;
    reportedSeq = 0;
    next.subscribe((state) => {
      if (session === next) sessionChanged(next, state);
    });
  }

  function disconnectLive(): void {
    session?.close();
    session = null;
    sessionStatus = null;
    peers = [];
    viewerCount = 0;
  }

  /** The session opened the live document (first load, or a reload it chose). */
  function loaded(): void {
    syncReadOnly();
    status = updatedStatus(loading);
    loading = { reason: "hello" };
    if (info) markSeen(Math.max(info.version, liveVersion));
    setTimeout(() => {
      if (session) publishThumb(session.state.seq);
    }, THUMB_OPEN_DELAY_MS);
  }

  function sessionChanged(own: DocSession, state: DocSessionState): void {
    sessionStatus = state.status;
    viewerCount = state.peers.length;
    peers = state.peers
      .filter((peer) => peer.client !== own.client && peer.name !== myName)
      .map((peer) => ({ name: peer.name, color: peerColor(peer.name) }));
    if (state.error && state.error !== reportedError) notify(state.error, "error");
    reportedError = state.error;
    const last = state.ops[0];
    if (!last || last.seq <= reportedSeq) return;
    reportedSeq = last.seq;
    // A new document (upload, blank, restore) arrives as a `replace` op; the session applies it like any other.
    if (last.type === "replace") status = updatedStatus({ reason: "upload", author: last.author });
    else if (last.client !== own.client) status = `updated by ${last.author}`;
  }

  /** A passing notice; the dot's tooltip keeps the last status for later. */
  function notify(text: string, tone: "info" | "error" = "info", action?: ToastAction): void {
    status = text;
    toast = { id: (toast?.id ?? 0) + 1, text, tone, action };
    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => (toast = null), tone === "error" || action ? 8000 : 3500);
  }

  function runToastAction(): void {
    const action = toast?.action;
    dismissToast();
    action?.run();
  }

  function dismissToast(): void {
    if (toastTimer) clearTimeout(toastTimer);
    toast = null;
  }

  function errorText(error: unknown): string {
    return error instanceof Error ? error.message : String(error);
  }

  function startRun(run: RunningExec): void {
    editor?.turnStarted();
    running = [...running, run];
  }

  function refreshVersions(): void {
    void refreshVersionsNow();
  }

  async function refreshVersionsNow(): Promise<void> {
    const next = await client?.versions().catch(() => undefined);
    if (!next) return;
    versions = next;
    offerSince();
  }

  /** Once per visit: what others wrote while this tab was away. */
  function offerSince(): void {
    if (since !== undefined) return;
    since = sinceLastVisit(versions, seenAtOpen);
    if (!since) return;
    notify(`Changed since your last visit by ${since.authors.join(", ")}`, "info", {
      label: "Show changes",
      run: showChangesSince,
    });
  }

  function showChangesSince(): void {
    if (!since) return;
    sideTab = "history";
    if (chatHidden) toggleChat();
    void preview(liveVersion, since.base);
  }

  /** A row click: the live row shows its own changes when highlighting, and a second click edits again. */
  function pick(target: number): void {
    const again = view.kind === "preview" && view.version === target && view.base === previousVersion(target);
    if (target === liveVersion && (again || !highlight)) return exitPreview();
    void preview(target);
  }

  /** Show a version read-only, highlighted against `base`, the version listed before it by default. */
  async function preview(target: number, base = previousVersion(target)): Promise<void> {
    if (!client) return;
    disconnectLive();
    show({ kind: "preview", version: target, base, comparing: null });
    const epoch = viewEpoch;
    status = `Opening ${label(target)}…`;
    try {
      const doc = await client.document(target);
      if (epoch !== viewEpoch) return;
      if (!doc) throw new Error(`${label(target)} is not stored`);
      const marked = highlight && base !== undefined && !office;
      const shown = marked ? await changesFrom(base, target, doc.bytes) : null;
      if (epoch !== viewEpoch) return;
      if (!(await openInTurn(epoch, shown ?? doc.bytes, doc.name, true))) return;
      if (epoch !== viewEpoch) return;
      view = { kind: "preview", version: target, base, comparing: shown ? (base ?? null) : null };
      const shownLabel = target === liveVersion ? "Live" : label(target);
      notify(shown ? `${shownLabel} · changes since ${baseLabel(base!)}` : `${shownLabel} · read-only`);
    } catch (error) {
      notify(errorText(error), "error");
    }
  }

  function previousVersion(target: number): number | undefined {
    return versions.findLast((entry) => entry.version < target)?.version;
  }

  /** `bytes` with the changes after `base` as tracked revisions by the writers who made them. */
  async function changesFrom(base: number, target: number, bytes: Uint8Array): Promise<Uint8Array | null> {
    const writers = versions.filter((entry) => entry.version > base && entry.version <= target);
    const last = writers.at(-1);
    if (!client || !last) return null;
    const before = await client.document(base);
    if (!before) return null;
    const { compareDocuments } = await import("@reductoai/docx/officejs");
    return compareDocuments(before.bytes, bytes, {
      author: [...new Set(writers.map((entry) => entry.author))].join(", "),
      date: new Date(last.at),
    });
  }

  function setHighlight(on: boolean): void {
    highlight = on;
    if (view.kind === "preview") void preview(view.version, view.base);
  }

  function exitPreview(): void {
    show({ kind: "live" });
    void connectLive();
  }

  async function restore(): Promise<void> {
    if (!client || view.kind !== "preview" || pending !== "none") return;
    const target = view.version;
    pending = "restoring";
    try {
      const next = await client.revert(target);
      show({ kind: "live" });
      await connectLive({ reason: "revert" });
      const from = label(target);
      await refreshVersionsNow();
      notify(`Restored ${from} as ${label(next)}`);
    } catch (error) {
      notify(errorText(error), "error");
    } finally {
      pending = "none";
    }
  }

  /** A blank document as the next version; over a live one it is a write like any other, so History restores it. */
  async function startBlank(): Promise<void> {
    if (!client || !canBlank) return;
    const replaced = hasDoc ? liveVersion : null;
    pending = "blanking";
    try {
      await client.blank();
      if (replaced === null) return notify(`Started a blank ${noun}`);
      notify(`Started a blank ${noun}`, "info", {
        label: "Undo",
        run: () => void restoreVersion(replaced),
      });
    } catch (error) {
      notify(errorText(error), "error");
    } finally {
      pending = "none";
    }
  }

  async function restoreVersion(target: number): Promise<void> {
    if (!client || pending !== "none") return;
    pending = "restoring";
    try {
      await client.revert(target);
      await refreshVersionsNow();
      notify(`Restored ${label(target)}`);
    } catch (error) {
      notify(errorText(error), "error");
    } finally {
      pending = "none";
    }
  }

  function updatedStatus({ reason, author }: Reload): string {
    if (reason === "hello") return "ready";
    return author ? `updated by ${author}` : "updated";
  }

  /** Opening a file draws its picture once the first paint has settled. */
  const THUMB_OPEN_DELAY_MS = 2_000;

  let follow = $state(prefs.followEdits);

  $effect(() => model.setScheme(theme.canvas));


  onMount(() => {
    if (fileId) {
      if (opened) file = opened;
      void fileOf(fileId).then((found) => {
        file = found;
        syncReadOnly();
      });
    }
    fitPhone();
    syncReadOnly();
    phoneQuery.addEventListener("change", phoneChanged);
    if (client) client.connect();
    else notify("No file in the URL: open a /d/<id> link.", "error");
    return () => {
      phoneQuery.removeEventListener("change", phoneChanged);
      disconnectLive();
      client?.close();
      if (toastTimer) clearTimeout(toastTimer);
    };
  });

  const hint = $derived(
    !fileId
      ? "No live file."
      : !hasDoc
        ? `Waiting for a ${noun}. Upload one to this file, or start from a blank one.`
        : "The agent's edits appear here as they run.",
  );

  const people = $derived([
    ...(myName ? [{ name: myName, color: peerColor(myName) }] : []),
    ...peers.filter((peer) => peer.name !== myName),
  ]);
  const here = $derived(people.map(({ name }) => (name === myName ? `${name} (you)` : name)).join(", "));
  const linkLabel = $derived(
    link === "open"
      ? `live · ${viewers} viewer${viewers === 1 ? "" : "s"}${here ? `: ${here}` : ""}`
      : link === "connecting"
        ? "connecting…"
        : "offline",
  );
</script>

{#snippet fileTitle(extra: import("svelte").Snippet)}
  <FileTitle
    {kind}
    {title}
    {link}
    linkLabel={status ? `${linkLabel} · ${status}` : linkLabel}
    onRename={canRename ? (name) => void rename(name) : undefined}
    blank={phone
      ? undefined
      : {
          label: hasDoc ? "Replace with blank" : `New blank ${noun}`,
          disabled: !canBlank,
          run: () => void startBlank(),
        }}
    history={versions.length > 1 ? showHistory : undefined}
    {exports}
    canExport={hasDoc}
    onShare={canShare ? openShare : undefined}
    {extra}
  />
{/snippet}

{#snippet trail()}
  {#if viewOnly && previewing === null}
    <span class="chip is-plain" title={readOnly ? "You can view this file" : "Open on a wider screen to edit"}>
      <Eye aria-hidden="true" />View only
    </span>
  {/if}
  {#if previewing !== null}
    <span class="chip is-warn" title="A stored version, read-only. Restore it from History.">
      {previewing === liveVersion ? "Live" : label(previewing)}{comparing !== null
        ? ` vs ${baseLabel(comparing)}`
        : ""} · read-only
      <button
        type="button"
        class="chip-exit"
        title="Back to live"
        aria-label="Back to live"
        disabled={restoring}
        onclick={exitPreview}><X aria-hidden="true" /></button
      >
    </span>
  {/if}
  <Presence {link} {people} count={viewers} label={status ? `${linkLabel} · ${status}` : linkLabel} />
  {#if canShare}
    <button type="button" class="share-button" title="Share" onclick={openShare}>
      <Users aria-hidden="true" /><span class="share-label">Share</span>
    </button>
  {/if}
  <button
    type="button"
    class="home-button"
    title={chatHidden ? "Show agent activity" : "Hide agent activity"}
    aria-label="Agent activity"
    aria-pressed={!chatHidden}
    onclick={toggleChat}
  >
    <PanelRight aria-hidden="true" />
  </button>
{/snippet}

{#snippet bar(place: import("../ui/dock/index.ts").BarPlace)}
  {#if office?.pptx}
    <PptxToolbar {...place} model={office.pptx} />
  {:else if office?.xlsx}
    <XlsxToolbar {...place} model={office.xlsx} />
  {:else if !office}
    <DocxToolbar {...place} {model} />
  {/if}
{/snippet}

{#snippet paneActions()}
  {#if !office}
    <button
      type="button"
      class="icon-button"
      title="Follow the agent's edits"
      aria-label="Follow the agent's edits"
      aria-pressed={follow}
      onclick={() => (follow = !follow)}><Crosshair aria-hidden="true" /></button
    >
  {/if}
  <button type="button" class="icon-button" title="Close pane" aria-label="Close pane" onclick={toggleChat}
    ><X aria-hidden="true" /></button
  >
{/snippet}

{#snippet side()}
  <SidePane
    bind:value={sideTab}
    label="Agent activity and history"
    actions={paneActions}
    tabs={[
      { id: "activity", label: "Activity" },
      { id: "history", label: "History", count: versions.length },
    ]}
  >
    {#snippet panel(id)}
      {#if id === "activity"}
        <ActivityLog {groups} {hint} />
      {:else}
        <HistoryPanel
          {versions}
          live={liveVersion}
          {previewing}
          {comparing}
          since={since?.base ?? null}
          {restoring}
          bind:highlight={() => highlight, setHighlight}
          onPreview={pick}
          onChangesSince={showChangesSince}
          onRestore={() => void restore()}
          onExit={exitPreview}
        />
      {/if}
    {/snippet}
  </SidePane>
{/snippet}

<DockedShell {kind} name={title} error={(office ? office.error : model.error) ?? ""} title={fileTitle} {trail} {bar} side={chatHidden ? undefined : side}>
  {#if office && OfficePane}
    <OfficePane
      surface={office}
      readOnly={model.readOnly}
      onBlank={awaitingUpload && canBlank ? () => void startBlank() : undefined}
    />
  {:else}
    <DocxPane
      bind:this={editor}
      {model}
      host={docx.host}
      bind:follow
      onBlank={awaitingUpload && canBlank ? () => void startBlank() : undefined}
    />
  {/if}
</DockedShell>

{#if toast}
  {#key toast.id}
    <div class="toast is-{toast.tone}" role={toast.tone === "error" ? "alert" : "status"} transition:fly={{ y: 8, duration: 160 }}>
      {#if toast.tone === "error"}<CircleAlert aria-hidden="true" />{/if}
      <span class="toast-text">{toast.text}</span>
      {#if toast.action}
        <button type="button" class="toast-action" onclick={runToastAction}>{toast.action?.label}</button>
      {/if}
      <button type="button" class="toast-close" aria-label="Dismiss" onclick={dismissToast}><X aria-hidden="true" /></button>
    </div>
  {/key}
{/if}

{#if sharing && file}
  <ShareDialog
    {file}
    onClose={() => {
      sharing = false;
      void fileOf(file!.id).then((found) => (file = found));
    }}
  />
{/if}
