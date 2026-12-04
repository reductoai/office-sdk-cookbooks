<script lang="ts">
  import { untrack } from "svelte";
  import { X } from "@lucide/svelte";
  import {
    Dialog,
    DialogBackdrop,
    DialogClose,
    DialogContent,
    DialogDescription,
    DialogTitle,
  } from "@ui-sdk/svelte/dialog";
  import type { FileView, LinkAccess } from "../../shared/protocol.ts";
  import { updateFile } from "../lib/api.ts";
  import Select from "../ui/Select.svelte";

  let { file, onClose }: { file: FileView; onClose: () => void } = $props();

  const LINK_ACCESS: { value: LinkAccess; label: string }[] = [
    { value: "none", label: "Only me" },
    { value: "view", label: "Anyone with the link can view" },
    { value: "edit", label: "Anyone with the link can edit" },
  ];

  let open = $state(true);
  let current = $state<FileView>(untrack(() => file));
  let error = $state("");
  let copied = $state(false);

  async function attempt(task: () => Promise<void>): Promise<void> {
    error = "";
    try {
      await task();
    } catch (cause) {
      error = cause instanceof Error ? cause.message : String(cause);
    }
  }

  const setLink = (next: LinkAccess) =>
    attempt(async () => void (current = await updateFile(current.id, { linkAccess: next })));

  async function copy(): Promise<void> {
    await navigator.clipboard.writeText(current.link);
    copied = true;
    setTimeout(() => (copied = false), 1500);
  }
</script>

<Dialog bind:open onOpenChange={(next) => !next && onClose()}>
  <DialogBackdrop class="backdrop" />
  <DialogContent class="dialog share-dialog">
    <header>
      <DialogTitle class="dialog-title">Share “{current.name}”</DialogTitle>
      <DialogClose class="icon-button" aria-label="Close"><X aria-hidden="true" /></DialogClose>
    </header>

    {#if error}<p class="error" role="alert">{error}</p>{/if}

    <div class="link-access">
      <span>General access</span>
      <Select
        value={current.linkAccess}
        items={LINK_ACCESS}
        ariaLabel="General access"
        onChange={(next) => void setLink(next)}
      />
    </div>

    <DialogDescription class="dialog-text">
      Anyone who opens the link gets the access you pick here.
    </DialogDescription>
    <div class="dialog-actions">
      <button type="button" class="chip" onclick={() => void copy()}>{copied ? "Copied" : "Copy link"}</button>
      <DialogClose class="chip primary">Done</DialogClose>
    </div>
  </DialogContent>
</Dialog>

<style>
  header,
  .link-access {
    display: flex;
    align-items: center;
    gap: 8px;
  }
  header {
    justify-content: space-between;
  }
  .link-access {
    justify-content: space-between;
  }
  .error {
    margin: 0;
    color: var(--danger);
  }
</style>
