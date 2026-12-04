<script lang="ts">
  import { flushSync, type Snippet } from "svelte";
  import { MediaQuery } from "svelte/reactivity";
  import { MenuSeparator } from "@ui-sdk/svelte/menu";
  import { Resizable, ResizableHandle, ResizablePanel } from "@ui-sdk/svelte/resizable";
  import { useShortcut } from "@ui-sdk/svelte/shortcuts";
  import type { FileKind } from "../../shared/protocol.ts";
  import { dock, JOINED, NARROW, nextDock } from "../lib/dock.svelte.ts";
  import type { BarPlace } from "../ui/dock/index.ts";
  import DockGroup from "./chrome/DockGroup.svelte";
  import { DOCK_KEYS } from "./chrome/dock-items.ts";
  import DockSwitch from "./chrome/DockSwitch.svelte";
  import ErrorMark from "./chrome/ErrorMark.svelte";
  import HomeButton from "./chrome/HomeButton.svelte";
  import ThemeGroup from "./chrome/ThemeGroup.svelte";

  /*
   * The floating layout every editor shares: a toolbar card docked on any side, the file's card beside it,
   * and the side pane as its own card. `bar` draws the kind's toolbar for a place; `children` is the editor.
   */
  let {
    kind,
    name,
    error,
    title,
    trail,
    bar,
    side,
    children,
  }: {
    kind: FileKind;
    name: string;
    error: string;
    /** The file title; its argument is the menu group the shell adds (toolbar position, appearance). */
    title: Snippet<[Snippet]>;
    /** Status and actions at the end of the title row. */
    trail?: Snippet;
    bar: Snippet<[BarPlace]>;
    /** The side pane, when open. */
    side?: Snippet;
    children: Snippet;
  } = $props();

  const RAIL = "48px";
  const narrow = new MediaQuery(NARROW.slice(1, -1));
  const wide = new MediaQuery(JOINED.slice(1, -1));
  const shown = $derived(narrow.current ? "bottom" : dock.current);
  const joined = $derived(shown === "top" && wide.current);
  const docked = $derived(shown === "left" || shown === "right");

  function moveDock(next: string | null): void {
    const update = () => dock.move(next);
    if (!document.startViewTransition) return update();
    document.startViewTransition(() => {
      update();
      flushSync();
    });
  }

  useShortcut(DOCK_KEYS, () => moveDock(nextDock(dock.current)), {
    description: "Move the toolbar",
    allowInInput: true,
    when: () => !matchMedia(NARROW).matches,
  });
</script>

<svelte:head><title>{name}</title></svelte:head>

{#snippet extra()}
  <DockGroup dock={dock.current} onDock={moveDock} />
  <MenuSeparator class="menu-sep" />
  <ThemeGroup />
{/snippet}

{#snippet lead()}
  <HomeButton />
  {@render title(extra)}
{/snippet}

{#snippet joinedTrail()}
  <ErrorMark {error} />
  {@render trail?.()}
{/snippet}

{#snippet dockPanel()}
  <ResizablePanel
    id="dock-{shown}"
    class="pane"
    defaultSize={shown === "left" ? RAIL : "232px"}
    minSize="176px"
    maxSize="320px"
    collapsible
    collapsedSize={RAIL}
  >
    {#snippet children(state)}
      {@render bar({ dock: shown, labels: !state.collapsed })}
    {/snippet}
  </ResizablePanel>
{/snippet}

{#snippet sidePanel()}
  {#if side}
    <ResizableHandle class="handle" aria-label="Resize side pane" />
    <ResizablePanel id="side" class="pane" defaultSize="400px" minSize="300px" maxSize="60%">
      {@render side()}
    </ResizablePanel>
  {/if}
{/snippet}

<div class="shell" data-dock={shown} data-kind={kind}>
  {#if !docked}
    {@render bar({ dock: shown, lead: joined ? lead : undefined, trail: joined ? joinedTrail : undefined })}
  {/if}
  <Resizable class="split" orientation={narrow.current ? "vertical" : "horizontal"} autoSaveId="office:split">
    {#if shown === "left"}
      {@render dockPanel()}
      <ResizableHandle class="handle" aria-label="Resize toolbar" />
    {/if}
    <ResizablePanel id="sheet" class="pane" minSize="320px">
      <main class="sheet" data-kind={kind}>
        {#if !joined}
          <header class="titlebar">
            {@render lead()}
            {#if error}<span class="titlebar-error">{error}</span>{/if}
            <span class="titlebar-spacer"></span>
            {@render trail?.()}
            {#if !narrow.current}<DockSwitch dock={dock.current} onDock={moveDock} />{/if}
          </header>
        {/if}
        {@render children()}
      </main>
    </ResizablePanel>
    {@render sidePanel()}
    {#if shown === "right"}
      <ResizableHandle class="handle" aria-label="Resize toolbar" />
      {@render dockPanel()}
    {/if}
  </Resizable>
</div>
