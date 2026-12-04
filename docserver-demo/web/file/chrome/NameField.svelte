<script lang="ts">
  /* An inline rename box: Enter or leaving it keeps the name, Escape drops the change. */
  let { name, onDone }: { name: string; onDone: (name: string | null) => void } = $props();

  let settled = false;

  function finish(value: string | null): void {
    if (settled) return;
    settled = true;
    const next = value?.trim() || null;
    onDone(next === name ? null : next);
  }

  function grab(input: HTMLInputElement): void {
    input.focus();
    input.select();
  }
</script>

<input
  class="name-field"
  aria-label="File name"
  maxlength="190"
  spellcheck="false"
  value={name}
  use:grab
  onkeydown={(event) => {
    if (event.key === "Enter") finish(event.currentTarget.value);
    if (event.key === "Escape") finish(null);
    event.stopPropagation();
  }}
  onblur={(event) => finish(event.currentTarget.value)}
/>
