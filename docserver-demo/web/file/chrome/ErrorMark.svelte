<script lang="ts">
  import { CircleAlert } from "@lucide/svelte";

  let { error }: { error: string } = $props();
</script>

{#if error}
  <span class="dock-error" role="alert" title={error}>
    <CircleAlert aria-hidden="true" />
    <span class="dock-error-text">{error}</span>
  </span>
{/if}
