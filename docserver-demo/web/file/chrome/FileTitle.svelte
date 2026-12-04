<script lang="ts" module>
  export interface ExportItem {
    label: string;
    ext: string;
    run: () => void;
  }

  export type LinkState = "connecting" | "open" | "closed";
</script>

<script lang="ts">
  import type { Snippet } from "svelte";
  import { Check, ChevronDown, CircleAlert, Download, FilePlus, History, LoaderCircle, Pencil, Users } from "@lucide/svelte";
  import { Menu, MenuContent, MenuItem, MenuItemIcon, MenuSeparator, MenuTrigger } from "@ui-sdk/svelte/menu";
  import type { FileKind } from "../../../shared/protocol.ts";
  import { KIND_ICON } from "../../lib/kinds.ts";
  import NameField from "./NameField.svelte";

  type Action = { label: string; disabled?: boolean; run: () => void };

  /* The file name as a menu trigger, or an inline rename box while renaming. `extra` adds groups at the end. */
  let {
    kind,
    title,
    link,
    linkLabel,
    onRename,
    blank,
    history,
    exports,
    canExport,
    onShare,
    extra,
  }: {
    kind: FileKind;
    title: string;
    link: LinkState;
    linkLabel: string;
    onRename?: (name: string) => void;
    blank?: Action;
    history?: () => void;
    exports: readonly ExportItem[];
    canExport: boolean;
    onShare?: () => void;
    extra?: Snippet;
  } = $props();

  let renaming = $state(false);
  const Icon = $derived(KIND_ICON[kind]);
  const status = $derived(link === "open" ? "saved" : link === "connecting" ? "saving" : "failed");
  const fileGroup = $derived(!!onRename || !!blank);
  const keepGroup = $derived(!!history || exports.length > 0);
</script>

{#if renaming}
  <NameField
    name={title}
    onDone={(name) => {
      renaming = false;
      if (name) onRename?.(name);
    }}
  />
{:else}
  <Menu>
    <MenuTrigger class="file" data-kind={kind} aria-label="File: {title}">
      <Icon class="titlebar-mark" aria-hidden="true" />
      <span class="titlebar-name">{title}</span>
      <span class="save-mark" data-status={status} role="status" aria-label={linkLabel} title={linkLabel}>
        {#if link === "open"}<Check aria-hidden="true" />{/if}
        {#if link === "connecting"}<LoaderCircle aria-hidden="true" />{/if}
        {#if link === "closed"}<CircleAlert aria-hidden="true" />{/if}
      </span>
      <ChevronDown class="caret" aria-hidden="true" />
    </MenuTrigger>
    <MenuContent class="menu" side="bottom" align="start" sideOffset={10}>
      {#if onRename}
        <MenuItem class="menu-item" onSelect={() => (renaming = true)}>
          <MenuItemIcon class="menu-icon"><Pencil /></MenuItemIcon>
          Rename
        </MenuItem>
      {/if}
      {#if blank}
        <MenuItem class="menu-item" disabled={blank.disabled} onSelect={blank.run}>
          <MenuItemIcon class="menu-icon"><FilePlus /></MenuItemIcon>
          {blank.label}
        </MenuItem>
      {/if}
      {#if fileGroup && keepGroup}<MenuSeparator class="menu-sep" />{/if}
      {#if history}
        <MenuItem class="menu-item" onSelect={history}>
          <MenuItemIcon class="menu-icon"><History /></MenuItemIcon>
          Version history
        </MenuItem>
      {/if}
      {#each exports as item (item.ext)}
        <MenuItem class="menu-item" disabled={!canExport} onSelect={item.run}>
          <MenuItemIcon class="menu-icon"><Download /></MenuItemIcon>
          Download {item.ext.replace(".", "").toUpperCase()}
        </MenuItem>
      {/each}
      {#if onShare}
        {#if fileGroup || keepGroup}<MenuSeparator class="menu-sep" />{/if}
        <MenuItem class="menu-item" onSelect={onShare}>
          <MenuItemIcon class="menu-icon"><Users /></MenuItemIcon>
          Share…
        </MenuItem>
      {/if}
      {#if extra}
        <MenuSeparator class="menu-sep" />
        {@render extra()}
      {/if}
    </MenuContent>
  </Menu>
{/if}
