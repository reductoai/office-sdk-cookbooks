<script lang="ts">
  import { Button } from "@ui-sdk/svelte/button";
  import { Input } from "@ui-sdk/svelte/input";
  import { Copy, Plus, Trash2 } from "lucide-svelte";
  import {
    duplicateRow,
    duplicateStep,
    type CellFill,
    type ProcessCell,
    type ProcessFlowState,
    type ProcessGroup,
  } from "../core/components/index.ts";
  import CheckRow from "./CheckRow.svelte";
  import Picker from "./Picker.svelte";
  import Row from "./Row.svelte";

  let { flow, onCommit }: { flow: ProcessFlowState; onCommit: (next: ProcessFlowState) => void } = $props();

  const NONE = "\u0000none";
  const STRIPES = [
    { value: "none", label: "None" },
    { value: "rows", label: "Rows" },
    { value: "columns", label: "Columns" },
  ];

  let steps = $derived(flow.steps.map((s) => ({ value: s.label, label: s.label })));
  const set = (patch: Partial<ProcessFlowState>) => onCommit({ ...flow, ...patch });
  const setGroup = (idx: number, patch: Partial<ProcessGroup>) =>
    set({ groups: flow.groups.map((g, i) => (i === idx ? { ...g, ...patch } : g)) });

  const FILLS = [
    { value: "none", label: "No fill" },
    { value: "tint", label: "Light" },
    { value: "accent", label: "Accent" },
    { value: "grey", label: "Grey" },
  ];
  let rows = $derived(flow.rows.map((r, i) => ({ value: String(i), label: r.title || `Row ${i + 1}` })));
  let rowTitles = $derived(flow.rows.map((r) => ({ value: r.title, label: r.title })));
  let cells = $derived(flow.cells ?? []);
  let stepPick = $state("");
  let rowPick = $state("0");
  let pickedStep = $derived(flow.steps.some((s) => s.label === stepPick) ? stepPick : (flow.steps[0]?.label ?? ""));
  let pickedRow = $derived(Number(rowPick) < flow.rows.length ? rowPick : "0");
  const setCell = (idx: number, patch: Partial<ProcessCell>) =>
    set({ cells: cells.map((c, i) => (i === idx ? { ...c, ...patch } : c)) });
  const addCell = () => {
    const first = flow.steps[0]?.label ?? "";
    set({ cells: [...cells, { row: flow.rows[0]?.title ?? "", from: first, to: flow.steps[1]?.label ?? first, fill: "tint" }] });
  };
</script>

<div class="cc-stack">
  <section class="cc-section">
    <span class="cc-section-title">Process flow</span>
    <Row label="Current step">
      <Picker
        label="Current step"
        value={flow.current ?? NONE}
        options={[{ value: NONE, label: "None (all in colour)" }, ...steps]}
        onChange={(v) => set({ current: v === NONE ? null : v })}
      />
    </Row>
    <Row label="Striping">
      <Picker
        label="Striping"
        value={flow.striping}
        options={STRIPES}
        onChange={(v) => set({ striping: v as ProcessFlowState["striping"] })}
      />
    </Row>
    <CheckRow label="Numbered steps" checked={flow.numbered} onChange={(numbered) => set({ numbered })} />
    <CheckRow label="Row titles" checked={flow.showRowTitles} onChange={(showRowTitles) => set({ showRowTitles })} />
    <Row label="Legend">
      <Input
        class="cc-input-sm"
        aria-label="Legend: what accent cells mean"
        placeholder="None"
        value={flow.legend ?? ""}
        onValueChange={(legend) => set({ legend: legend.trim() ? legend : undefined })}
      />
    </Row>
  </section>

  <section class="cc-section">
    <div class="cc-section-row">
      <span class="cc-section-title">Group bars</span>
      <Button
        class="cc-mini-btn"
        onclick={() =>
          set({
            groups: [
              ...flow.groups,
              { label: "Phase", from: flow.steps[0]?.label ?? "", to: flow.steps[flow.steps.length - 1]?.label ?? "" },
            ],
          })}
      >
        <Plus /> Group
      </Button>
    </div>
    {#each flow.groups as group, idx (idx)}
      <Row label={"Group " + (idx + 1)}>
        <Input
          class="cc-input-sm"
          aria-label="Group label"
          value={group.label}
          onValueChange={(label) => setGroup(idx, { label })}
        />
        <Picker label="Group start" value={group.from} options={steps} onChange={(from) => setGroup(idx, { from })} />
        <span class="cc-muted" aria-hidden="true">→</span>
        <Picker label="Group end" value={group.to} options={steps} onChange={(to) => setGroup(idx, { to })} />
        <Button
          class="cc-del-btn"
          aria-label="Remove group"
          onclick={() => set({ groups: flow.groups.filter((_, i) => i !== idx) })}
        >
          <Trash2 />
        </Button>
      </Row>
    {/each}
    <p class="cc-muted">Overlapping groups stack in lanes above the steps. Edit steps and rows in Data.</p>
  </section>

  <section class="cc-section">
    <span class="cc-section-title">Duplicate</span>
    <Row label="Step">
      <Picker label="Step to duplicate" value={pickedStep} options={steps} onChange={(v) => (stepPick = v)} />
      <Button class="cc-mini-btn" onclick={() => onCommit(duplicateStep(flow, pickedStep))}>
        <Copy /> To the right
      </Button>
    </Row>
    <Row label="Row">
      <Picker label="Row to duplicate" value={pickedRow} options={rows} onChange={(v) => (rowPick = v)} />
      <Button class="cc-mini-btn" onclick={() => onCommit(duplicateRow(flow, Number(pickedRow)))}>
        <Copy /> Below
      </Button>
    </Row>
  </section>

  <section class="cc-section">
    <div class="cc-section-row">
      <span class="cc-section-title">Text boxes</span>
      <Button class="cc-mini-btn" onclick={addCell}><Plus /> Text box</Button>
    </div>
    {#each cells as cell, idx (idx)}
      <Row label={"Box " + (idx + 1)}>
        <Picker label="Text box start" value={cell.from} options={steps} onChange={(from) => setCell(idx, { from })} />
        <span class="cc-muted" aria-hidden="true">→</span>
        <Picker label="Text box end" value={cell.to} options={steps} onChange={(to) => setCell(idx, { to })} />
        <Button class="cc-del-btn" aria-label="Remove text box" onclick={() => set({ cells: cells.filter((_, i) => i !== idx) })}>
          <Trash2 />
        </Button>
      </Row>
      <Row label="Row" sub>
        <Picker label="Text box row" value={cell.row} options={rowTitles} onChange={(row) => setCell(idx, { row })} />
      </Row>
      <Row label="Fill" sub>
        <Picker
          label="Text box fill"
          value={cell.fill ?? "none"}
          options={FILLS}
          onChange={(fill) => setCell(idx, { fill: fill as CellFill })}
        />
      </Row>
      <CheckRow label="Bold" sub checked={cell.bold ?? false} onChange={(bold) => setCell(idx, { bold })} />
    {/each}
    <p class="cc-muted">A text box spans its steps in one row and shows the first step's text; the other cells under it are hidden.</p>
  </section>
</div>
