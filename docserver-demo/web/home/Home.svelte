<script lang="ts">
  import { onMount, untrack } from "svelte";
  import { SvelteSet } from "svelte/reactivity";
  import {
    Ellipsis,
    ExternalLink,
    LayoutGrid,
    Link,
    List,
    Paintbrush,
    Pencil,
    Search,
    Trash2,
    Upload,
    Users,
    X,
  } from "@lucide/svelte";
  import { Menu, MenuContent, MenuItem, MenuItemIcon, MenuSeparator, MenuTrigger } from "@ui-sdk/svelte/menu";
  import {
    SegmentedControl,
    SegmentedControlIndicator,
    SegmentedControlItem,
  } from "@ui-sdk/svelte/segmented-control";
  import { useShortcut } from "@ui-sdk/svelte/shortcuts";
  import type { FileKind, FileView, Me } from "../../shared/protocol.ts";
  import { createBlank, deleteFile, deleteFiles, fileOf, listFiles, me, setName, updateFile } from "../lib/api.ts";
  import { formatAge } from "../lib/format.ts";
  import { KIND_ICON, KIND_LABEL } from "../lib/kinds.ts";
  import { initials, peerColor } from "../lib/people.ts";
  import ThemeButton from "../file/chrome/ThemeButton.svelte";
  import ThemeGroup from "../file/chrome/ThemeGroup.svelte";
  import {
    batches,
    type FileFilter,
    FILTERS,
    groupByDate,
    idRange,
    isEmptyUntitled,
    listSearch,
  } from "./home.ts";
  import ShareDialog from "../file/ShareDialog.svelte";
  import UploadPanel from "./UploadPanel.svelte";
  import { UPLOAD_ACCEPT, UPLOAD_MAX, UploadQueue } from "./uploads.svelte.ts";
  import ConfirmDialog from "../ui/ConfirmDialog.svelte";
  import TextDialog from "../ui/TextDialog.svelte";
  import type { ConfirmRequest, TextRequest } from "../ui/dialogs.ts";

  type View = "grid" | "list";
  const VIEW_KEY = "office:view";
  const isView = (value: unknown): value is View => value === "grid" || value === "list";
  const isFilter = (value: unknown): value is FileFilter => FILTERS.some((each) => each.value === value);

  let who = $state<Me | null>(null);
  const CACHE_KEY = "office.home";
  const cached = readCache();
  let files = $state<FileView[] | null>(cached);
  let error = $state("");
  let working = $state("");
  let sharing = $state<FileView | null>(null);
  let confirming = $state<ConfirmRequest | null>(null);
  let asking = $state<TextRequest | null>(null);
  let picker = $state<HTMLInputElement>();
  let now = $state(Date.now());
  let filter = $state<FileFilter>("all");
  let query = $state("");
  let view = $state<View>(readView());

  /** The next page of the list: none left, one to fetch at `cursor`, or that fetch running. */
  type Paging = { kind: "end" } | { kind: "more"; cursor: string } | { kind: "loading"; cursor: string };
  let paging = $state<Paging>({ kind: "end" });
  const hasMore = $derived(paging.kind !== "end");
  const loadingMore = $derived(paging.kind === "loading");
  const pagingFrom = (cursor: string | null): Paging => (cursor ? { kind: "more", cursor } : { kind: "end" });
  let shownSearching = $state(false);
  let listing = 0;
  let listedQuery = "";

  const searching = $derived(filter !== "all" || query.trim() !== "");
  const groups = $derived(groupByDate(files ?? [], now));
  const untouched = $derived(files?.filter(isEmptyUntitled) ?? []);
  let unpainted = $state(new Set<string>());

  const selected = new SvelteSet<string>();
  let anchor: string | null = null;
  const owned = $derived(view === "list" ? (files?.filter((file) => file.role === "owner") ?? []) : []);
  const picked = $derived(owned.filter((file) => selected.has(file.id)));
  const allPicked = $derived(owned.length > 0 && picked.length === owned.length);

  function readView(): View {
    try {
      const value = localStorage.getItem(VIEW_KEY);
      return isView(value) ? value : "grid";
    } catch {
      return "grid";
    }
  }

  function chooseView(value: string | null): void {
    if (!isView(value)) return;
    view = value;
    try {
      localStorage.setItem(VIEW_KEY, value);
    } catch {
      // Storage blocked: the choice lasts for this page only.
    }
  }

  function clearSelection(): void {
    selected.clear();
    anchor = null;
  }

  useShortcut("escape", clearSelection, {
    description: "Clear selection",
    when: () => picked.length > 0 && !confirming && !asking && !sharing,
  });

  /** A shift-click sets the whole run from the last clicked row to this one. */
  function toggle(event: MouseEvent, file: FileView): void {
    const on = !selected.has(file.id);
    const run = event.shiftKey ? idRange(owned.map((each) => each.id), anchor, file.id) : [file.id];
    for (const id of run) {
      if (on) selected.add(id);
      else selected.delete(id);
    }
    anchor = file.id;
  }

  function toggleAll(): void {
    if (allPicked) return clearSelection();
    for (const file of owned) selected.add(file.id);
  }

  async function deleteMany(ids: readonly string[]): Promise<void> {
    const gone = new Set<string>();
    try {
      for (const batch of batches(ids)) {
        for (const id of (await deleteFiles(batch)).deleted) gone.add(id);
      }
    } finally {
      if (gone.size > 0) drop(gone);
    }
    if (gone.size < ids.length) throw new Error(`${ids.length - gone.size} of ${ids.length} files could not be deleted`);
  }

  function removeSelected(): void {
    const doomed = picked;
    const count = doomed.length;
    if (count === 0) return;
    confirming = {
      title: count === 1 ? `Delete “${doomed[0]!.name}”?` : `Delete ${count} files?`,
      body: "People and agents you shared them with lose access.",
      action: "Delete",
      danger: true,
      run: () => void run("Deleting…", () => deleteMany(doomed.map((file) => file.id))),
    };
  }

  async function refresh(): Promise<void> {
    const ticket = ++listing;
    try {
      const page = await listFiles(listSearch(filter, query));
      if (ticket !== listing) return;
      files = page.files;
      paging = pagingFrom(page.next);
      now = Date.now();
      shownSearching = searching;
      if (!searching) writeCache(page.files);
    } catch (cause) {
      error = message(cause);
    }
  }

  async function more(): Promise<void> {
    if (paging.kind !== "more") return;
    const { cursor } = paging;
    const ticket = listing;
    paging = { kind: "loading", cursor };
    try {
      const page = await listFiles(listSearch(filter, query, cursor));
      if (ticket !== listing) return;
      files = [...(files ?? []), ...page.files];
      paging = pagingFrom(page.next);
    } catch (cause) {
      error = message(cause);
    } finally {
      if (paging.kind === "loading") paging = { kind: "more", cursor };
    }
  }

  function nearEnd(node: HTMLElement) {
    const seen = new IntersectionObserver((entries) => entries.some((e) => e.isIntersecting) && void more(), {
      root: node.closest(".home"),
      rootMargin: "600px 0px",
    });
    seen.observe(node);
    return { destroy: () => seen.disconnect() };
  }

  function replace(file: FileView): void {
    files = files && files.map((each) => (each.id === file.id ? file : each));
  }

  function drop(ids: ReadonlySet<string>): void {
    for (const id of ids) selected.delete(id);
    files = files?.filter((file) => !ids.has(file.id)) ?? null;
    if (!searching) writeCache(files ?? []);
    if (files?.length === 0 && hasMore) void refresh();
  }

  /** The last unfiltered first page, so a return to home paints at once and then refreshes. */
  function readCache(): FileView[] | null {
    try {
      const value: unknown = JSON.parse(sessionStorage.getItem(CACHE_KEY) ?? "null");
      return Array.isArray(value) ? (value as FileView[]) : null;
    } catch {
      return null;
    }
  }

  function writeCache(list: FileView[]): void {
    try {
      sessionStorage.setItem(CACHE_KEY, JSON.stringify(list));
    } catch {
      // Storage blocked: home still works, only slower to paint.
    }
  }

  function message(cause: unknown): string {
    return cause instanceof Error ? cause.message : String(cause);
  }

  async function run(label: string, task: () => Promise<void>): Promise<void> {
    working = label;
    error = "";
    try {
      await task();
    } catch (cause) {
      error = message(cause);
    } finally {
      working = "";
    }
  }

  /** Opens a file this page just made; main.ts mounts the editor in place. */
  const {
    openFile = (file: FileView, search = "") => location.assign(`/d/${file.id}${search}`),
  }: { openFile?: (file: FileView, search?: string) => void } = $props();
  const open = (file: FileView) => openFile(file);

  /** A plain click opens the file in this page; a modified or middle click keeps the link's own behaviour. */
  function openInPlace(event: MouseEvent, file: FileView): void {
    if (event.button !== 0 || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
    event.preventDefault();
    open(file);
  }

  const KINDS: readonly FileKind[] = ["docx", "xlsx", "pptx"];

  function newBlank(kind: FileKind): Promise<void> {
    return run("Creating…", async () => open(await createBlank(kind)));
  }

  const uploads = new UploadQueue(
    () => void refresh(),
    (lone) => {
      if (lone) open(lone);
    },
  );

  function upload(event: Event): void {
    const input = event.currentTarget as HTMLInputElement;
    const chosen = [...(input.files ?? [])];
    input.value = "";
    uploads.add(chosen);
  }

  function keepWhileUploading(event: BeforeUnloadEvent): void {
    if (uploads.active > 0) event.preventDefault();
  }

  let dragging = $state(false);
  const carriesFiles = (event: DragEvent) => event.dataTransfer?.types.includes("Files") ?? false;

  function dragOver(event: DragEvent): void {
    if (!carriesFiles(event)) return;
    event.preventDefault();
    if (event.dataTransfer) event.dataTransfer.dropEffect = "copy";
    dragging = true;
  }

  function dragLeave(event: DragEvent): void {
    const home = event.currentTarget as HTMLElement;
    if (!home.contains(event.relatedTarget as Node | null)) dragging = false;
  }

  function dropFile(event: DragEvent): void {
    if (!carriesFiles(event)) return;
    event.preventDefault();
    dragging = false;
    uploads.add([...(event.dataTransfer?.files ?? [])]);
  }

  function rename(file: FileView): void {
    asking = {
      title: "Rename",
      label: "File name",
      value: file.name,
      action: "Rename",
      run: (name) => {
        if (name === file.name) return;
        void run("Renaming…", async () => {
          replace(await updateFile(file.id, { name }));
        });
      },
    };
  }

  function remove(file: FileView): void {
    confirming = {
      title: `Delete “${file.name}”?`,
      body: "People and agents you shared it with lose access.",
      action: "Delete",
      danger: true,
      run: () =>
        void run("Deleting…", async () => {
          await deleteFile(file.id);
          drop(new Set([file.id]));
        }),
    };
  }

  function cleanUp(): void {
    const doomed = untouched;
    const count = doomed.length;
    confirming = {
      title: `Delete ${count} empty untitled ${count === 1 ? "file" : "files"}?`,
      body: "These files have their default name and no edits since they were made.",
      action: "Delete",
      danger: true,
      run: () => void run("Cleaning up…", () => deleteMany(doomed.map((file) => file.id))),
    };
  }

  async function copyLink(file: FileView): Promise<void> {
    await navigator.clipboard.writeText(file.link);
    working = "Link copied";
    setTimeout(() => (working = ""), 1500);
  }

  function act(file: FileView, action: string): void {
    if (action === "open") open(file);
    else if (action === "link") void copyLink(file);
    else if (action === "share") sharing = file;
    else if (action === "rename") rename(file);
    else if (action === "delete") remove(file);
  }

  const ownerLabel = (file: FileView) => (file.role === "owner" ? "me" : file.owner);

  function askName(): void {
    if (!who) return;
    const current = who;
    asking = {
      title: "Your name",
      label: "Name people and agents see on your cursor, edits and files",
      value: current.name,
      action: "Save",
      run: (name) => {
        if (name === current.name) return;
        void run("Saving…", async () => {
          who = { ...current, name: await setName(name) };
        });
      },
    };
  }

  $effect(() => {
    const typed = query !== listedQuery;
    void filter;
    listedQuery = query;
    untrack(clearSelection);
    const wait = setTimeout(() => void refresh(), typed && query.trim() ? 200 : 0);
    return () => clearTimeout(wait);
  });

  onMount(() => {
    void me().then((value) => (who = value)).catch((cause) => (error = message(cause)));
    const tick = setInterval(() => (now = Date.now()), 60_000);
    return () => clearInterval(tick);
  });
</script>

<svelte:head><title>Office</title></svelte:head>

{#snippet fileMenu(file: FileView)}
  <Menu onAction={(value) => act(file, String(value))}>
    <MenuTrigger class="card-menu" aria-label="More for {file.name}">
      <Ellipsis aria-hidden="true" />
    </MenuTrigger>
    <MenuContent class="menu" side="bottom" align="end" sideOffset={6}>
      <MenuItem class="menu-item" value="open">
        <MenuItemIcon class="menu-icon"><ExternalLink /></MenuItemIcon>
        Open
      </MenuItem>
      <MenuItem class="menu-item" value="link">
        <MenuItemIcon class="menu-icon"><Link /></MenuItemIcon>
        Copy link
      </MenuItem>
      {#if file.role === "owner"}
        <MenuItem class="menu-item" value="share">
          <MenuItemIcon class="menu-icon"><Users /></MenuItemIcon>
          Share…
        </MenuItem>
      {/if}
      {#if file.role !== "view"}
        <MenuItem class="menu-item" value="rename">
          <MenuItemIcon class="menu-icon"><Pencil /></MenuItemIcon>
          Rename…
        </MenuItem>
      {/if}
      {#if file.role === "owner"}
        <MenuSeparator class="menu-sep" />
        <MenuItem class="menu-item" value="delete" destructive>
          <MenuItemIcon class="menu-icon"><Trash2 /></MenuItemIcon>
          Delete…
        </MenuItem>
      {/if}
    </MenuContent>
  </Menu>
{/snippet}

{#snippet meta(file: FileView)}
  {formatAge(now - file.updatedAt)}{file.role !== "owner" ? ` · ${ownerLabel(file)}` : ""}{file.linkAccess !== "none"
    ? ` · link can ${file.linkAccess}`
    : ""}
{/snippet}

<div
  class="home"
  data-dragging={dragging ? "" : undefined}
  ondragover={dragOver}
  ondragleave={dragLeave}
  ondrop={dropFile}
  role="presentation"
>
  <header class="home-bar">
    <span class="brand">
      <LayoutGrid aria-hidden="true" />
      Office
    </span>
    <label class="search">
      <Search aria-hidden="true" />
      <input type="search" placeholder="Search files" aria-label="Search files" bind:value={query} />
    </label>
    {#if working}<span class="home-status" role="status">{working}</span>{/if}
    <button type="button" class="chip" disabled={!!working} onclick={() => picker?.click()}>
      <Upload aria-hidden="true" />
      <span class="chip-text">Upload</span>
    </button>
    {#if who}
      <Menu>
        <MenuTrigger class="account-trigger" aria-label="Account: {who.name}" title="Account: {who.name}">
          <span class="avatar" style:--avatar={peerColor(who.id)}>{initials(who.name)}</span>
        </MenuTrigger>
        <MenuContent class="menu account-menu" side="bottom" align="end" sideOffset={8}>
          <div class="account">
            <span class="avatar is-large" style:--avatar={peerColor(who.id)} aria-hidden="true">{initials(who.name)}</span>
            <span><strong>{who.name}</strong><span>Your name in shared files</span></span>
          </div>
          <MenuSeparator class="menu-sep" />
          <MenuItem class="menu-item" onSelect={askName}>
            <MenuItemIcon class="menu-icon"><Pencil /></MenuItemIcon>
            Change name…
          </MenuItem>
          <MenuSeparator class="menu-sep" />
          <ThemeGroup />
        </MenuContent>
      </Menu>
    {:else}
      <ThemeButton />
    {/if}
  </header>
  <input bind:this={picker} type="file" accept={UPLOAD_ACCEPT.join(",")} multiple hidden onchange={upload} />

  <main class="home-body">
    {#if error}<p class="home-error" role="alert">{error}</p>{/if}

    <section aria-labelledby="new-heading">
      <h2 id="new-heading" class="home-heading">New</h2>
      <div class="templates">
        {#each KINDS as kind (kind)}
          {@const Icon = KIND_ICON[kind]}
          <button type="button" class="template" disabled={!!working} onclick={() => void newBlank(kind)}>
            <span class="template-face" data-kind={kind}><Icon aria-hidden="true" /></span>
            <span class="template-label">Blank {KIND_LABEL[kind].toLowerCase()}</span>
          </button>
        {/each}
      </div>
    </section>

    <section aria-labelledby="recent-heading">
      <div class="home-row">
        <h2 id="recent-heading" class="home-heading">{query.trim() ? "Results" : "Recent"}</h2>
        {#if picked.length > 0}
          <div class="selection-bar" role="toolbar" aria-label="Selected files">
            <button
              type="button"
              class="selection-button icon"
              onclick={clearSelection}
              title="Clear selection (Esc)"
              aria-label="Clear selection"
            >
              <X aria-hidden="true" />
            </button>
            <span class="selection-count" aria-live="polite">{picked.length} selected</span>
            <span class="home-spacer"></span>
            <button type="button" class="selection-button danger" disabled={!!working} onclick={removeSelected}>
              <Trash2 aria-hidden="true" />
              Delete
            </button>
          </div>
        {:else}
          <span class="home-spacer"></span>
          {#if untouched.length > 0}
            <button
              type="button"
              class="selection-button"
              disabled={!!working}
              onclick={cleanUp}
              title="Delete untitled files that were never edited"
            >
              <Paintbrush aria-hidden="true" />
              Clean up {untouched.length}
            </button>
          {/if}
          <SegmentedControl
            class="kind-filter"
            aria-label="Show"
            value={filter}
            onValueChange={(value) => isFilter(value) && (filter = value)}
          >
            <SegmentedControlIndicator />
            {#each FILTERS as each (each.value)}
              <SegmentedControlItem value={each.value}>{each.label}</SegmentedControlItem>
            {/each}
          </SegmentedControl>
          <SegmentedControl class="kind-filter view-switch" aria-label="View" value={view} onValueChange={chooseView}>
            <SegmentedControlIndicator />
            <SegmentedControlItem value="grid" aria-label="Grid view" title="Grid view">
              <LayoutGrid aria-hidden="true" />
            </SegmentedControlItem>
            <SegmentedControlItem value="list" aria-label="List view" title="List view">
              <List aria-hidden="true" />
            </SegmentedControlItem>
          </SegmentedControl>
        {/if}
      </div>

      {#if files === null}
        <div class="home-loading" aria-busy="true"></div>
      {:else if files.length === 0}
        <p class="home-empty">
          {searching || shownSearching
            ? "No file matches."
            : `No files yet. Start a new one, or drop up to ${UPLOAD_MAX} Word, PDF, Excel or PowerPoint files here.`}
        </p>
      {:else if view === "grid"}
        <ul class="files">
          {#each files as file (file.id)}
            {@const Icon = KIND_ICON[file.kind]}
            <li class="card" data-kind={file.kind}>
              <a class="card-link" href="/d/{file.id}" aria-label={file.name} onclick={(event) => openInPlace(event, file)}>
                <span class="thumb" data-kind={file.kind}>
                  {#if unpainted.has(file.id)}
                    <Icon aria-hidden="true" />
                  {:else}
                    <img
                      src="/f/{file.id}/thumb?v={file.updatedAt}"
                      alt=""
                      loading="lazy"
                      draggable="false"
                      onerror={() => (unpainted = new Set(unpainted).add(file.id))}
                    />
                  {/if}
                </span>
              </a>
              <div class="card-info">
                <Icon class="card-mark" aria-hidden="true" />
                <div class="card-text">
                  <span class="card-name" title={file.name}>{file.name}</span>
                  <span class="card-meta">{@render meta(file)}</span>
                </div>
                {@render fileMenu(file)}
              </div>
            </li>
          {/each}
        </ul>
      {:else}
        <table class="rows" data-selecting={picked.length ? "" : undefined}>
          <thead>
            <tr>
              <th class="pick-col">
                <input
                  type="checkbox"
                  class="pick"
                  aria-label="Select all files you own"
                  title="Select all files you own"
                  disabled={owned.length === 0}
                  checked={allPicked}
                  indeterminate={picked.length > 0 && !allPicked}
                  onclick={toggleAll}
                />
              </th>
              <th>Name</th>
              <th>Updated</th>
              <th class="size-col">Owner</th>
              <th class="actions-col" aria-label="Actions"></th>
            </tr>
          </thead>
          {#each groups as group (group.label)}
            <tbody>
              <tr class="group"><th colspan="5">{group.label}</th></tr>
              {#each group.files as file (file.id)}
                {@const Icon = KIND_ICON[file.kind]}
                <tr data-selected={selected.has(file.id) ? "" : undefined}>
                  <td class="pick-cell">
                    {#if file.role === "owner"}
                      <input
                        type="checkbox"
                        class="pick"
                        aria-label="Select {file.name}"
                        checked={selected.has(file.id)}
                        onclick={(event) => toggle(event, file)}
                      />
                    {/if}
                  </td>
                  <td class="row-name">
                    <a class="row-link" data-kind={file.kind} href="/d/{file.id}" onclick={(event) => openInPlace(event, file)}>
                      <Icon aria-hidden="true" />
                      <span>{file.name}</span>
                    </a>
                  </td>
                  <td class="row-meta">{formatAge(now - file.updatedAt)}</td>
                  <td class="row-meta size-col">{ownerLabel(file)}</td>
                  <td class="row-actions">{@render fileMenu(file)}</td>
                </tr>
              {/each}
            </tbody>
          {/each}
        </table>
      {/if}
      {#if files && hasMore}
        {#key files.length}
          <button type="button" class="chip home-more" use:nearEnd disabled={loadingMore} onclick={more}>
            {loadingMore ? "Loading…" : "Show more"}
          </button>
        {/key}
      {/if}
    </section>
  </main>

  <footer class="home-foot">
    <span class="home-foot-note">
      <Users aria-hidden="true" />
      <span>Share a file's link to edit it together, live, with people and agents.</span>
    </span>
    <a
      class="home-foot-sdk"
      href="https://docs.reducto.ai/office"
      target="_blank"
      rel="noopener noreferrer"
      aria-label="Built with Reducto Office SDK"
    >
      Built with
      <svg viewBox="0.5547 1.1221 14.9005 16.793" fill="currentColor" aria-hidden="true">
        <path
          fill-rule="evenodd"
          clip-rule="evenodd"
          d="M15.4552 1.12207H0.554688V17.9151H9.72298L15.4552 12.1376V1.12207ZM2.01357 2.58095H13.9963V9.81022H8.42687V16.4562H2.01401V9.81022H2.01357V2.58095Z"
        />
      </svg>
      <strong>Office SDK</strong>
    </a>
  </footer>
  <div class="drop-hint" aria-hidden="true">
    <Upload />
    Drop up to {UPLOAD_MAX} Word, PDF, Excel or PowerPoint files to upload them
  </div>
</div>

<ConfirmDialog bind:request={confirming} />
<TextDialog bind:request={asking} />
<UploadPanel queue={uploads} onOpen={open} />
<svelte:window onbeforeunload={keepWhileUploading} />

{#if sharing}
  <ShareDialog
    file={sharing}
    onClose={() => {
      const id = sharing?.id;
      sharing = null;
      if (id) void fileOf(id).then((file) => file && replace(file));
    }}
  />
{/if}
