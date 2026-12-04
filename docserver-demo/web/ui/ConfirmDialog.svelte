<script lang="ts">
  import {
    AlertDialog,
    AlertDialogBackdrop,
    AlertDialogClose,
    AlertDialogContent,
    AlertDialogDescription,
    AlertDialogTitle,
  } from "@ui-sdk/svelte/alert-dialog";
  import type { ConfirmRequest } from "./dialogs.ts";

  let { request = $bindable() }: { request: ConfirmRequest | null } = $props();

  let shown = $state<ConfirmRequest | null>(null);
  $effect.pre(() => {
    if (request) shown = request;
  });

  function settle(open: boolean, returnValue: string | undefined): void {
    if (open) return;
    const run = returnValue === "confirm" ? request?.run : undefined;
    request = null;
    run?.();
  }
</script>

<AlertDialog open={request !== null} onOpenChange={(open, details) => settle(open, details.returnValue)}>
  <AlertDialogBackdrop class="backdrop" />
  <AlertDialogContent class="dialog">
    <AlertDialogTitle class="dialog-title">{shown?.title}</AlertDialogTitle>
    <AlertDialogDescription class="dialog-text">{shown?.body}</AlertDialogDescription>
    <div class="dialog-actions">
      <AlertDialogClose class="chip">Cancel</AlertDialogClose>
      <AlertDialogClose class={shown?.danger ? "chip danger" : "chip primary"} value="confirm">
        {shown?.action}
      </AlertDialogClose>
    </div>
  </AlertDialogContent>
</AlertDialog>
