<script lang="ts">
  import type { SVGAttributes } from "svelte/elements";

  let props: SVGAttributes<SVGSVGElement> = $props();
</script>

<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" {...props}>
  <path d="M5 6h14" />
  <path d="M11 14a1.5 1.5 0 1 1 1.5 1.5c0 1.8-.8 3.3-2.5 4.5" />
</svg>
