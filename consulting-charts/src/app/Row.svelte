<script lang="ts">
  import type { Snippet } from "svelte";

  /** One option: its label in the fixed label column, its control in the control column. */
  let {
    label,
    sub = false,
    wide = false,
    top = false,
    swatch,
    children,
  }: {
    label: string;
    /** A detail of the row above it (a series' line style): the label steps in, the control stays in line. */
    sub?: boolean;
    /** The label is a name (a series): it takes the free width and the control keeps a narrow column. */
    wide?: boolean;
    /** The control spans several lines (a palette grid): the label sits level with its first line. */
    top?: boolean;
    /** A colour shown before the label, as for a series. */
    swatch?: string;
    children: Snippet;
  } = $props();
</script>

<div class={["cc-row", sub && "is-sub", wide && "is-wide", top && "is-top"]}>
  <span class="cc-row-label" title={label}>
    {#if swatch}<span class="cc-swatch" style:background={swatch}></span>{/if}
    <span class="cc-row-text">{label}</span>
  </span>
  <div class="cc-row-control">
    {@render children()}
  </div>
</div>
