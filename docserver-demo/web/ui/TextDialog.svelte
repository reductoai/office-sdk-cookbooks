<script lang="ts">
  import { Dialog, DialogBackdrop, DialogClose, DialogContent, DialogTitle } from "@ui-sdk/svelte/dialog";
  import type { TextRequest } from "./dialogs.ts";

  let { request = $bindable() }: { request: TextRequest | null } = $props();

  let shown = $state<TextRequest | null>(null);
  let value = $state("");
  let box = $state<HTMLInputElement>();

  $effect.pre(() => {
    if (!request) return;
    shown = request;
    value = request.value;
  });

  function submit(event: SubmitEvent): void {
    event.preventDefault();
    const run = request?.run;
    const text = value.trim();
    if (!text) return;
    request = null;
    run?.(text);
  }
</script>

<Dialog
  open={request !== null}
  onOpenChange={(open) => !open && (request = null)}
>
  <DialogBackdrop class="backdrop" />
  <DialogContent class="dialog" initialFocus={() => box}>
    <form class="dialog-form" onsubmit={submit}>
      <DialogTitle class="dialog-title">{shown?.title}</DialogTitle>
      <input bind:this={box} bind:value class="dialog-input" aria-label={shown?.label} spellcheck="false" onfocus={(e) => e.currentTarget.select()} />
      <div class="dialog-actions">
        <DialogClose class="chip" type="button">Cancel</DialogClose>
        <button type="submit" class="chip primary" disabled={!value.trim()}>{shown?.action}</button>
      </div>
    </form>
  </DialogContent>
</Dialog>
