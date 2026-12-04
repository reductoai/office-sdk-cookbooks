<script lang="ts">
  import { Button } from "@ui-sdk/svelte/button";
  import { Checkbox, CheckboxIndicator } from "@ui-sdk/svelte/checkbox";
  import { Input } from "@ui-sdk/svelte/input";
  import { Check, Copy, Plus, Trash2 } from "lucide-svelte";
  import {
    duplicateRow,
    duplicateStep,
    type CellFill,
    type ProcessCell,
    type ProcessFlowState,
    type ProcessGroup,
  } from "../core/components/index.ts";
  import Picker from "./Picker.svelte";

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

<div class="tc-stack">
  <section class="tc-section">
    <span class="tc-section-title">Process Flow</span>
    <div class="tc-inline-fields">
      <label>
        <span>Current step</span>
        <Picker
          label="Current step"
          value={flow.current ?? NONE}
          options={[{ value: NONE, label: "None (all in colour)" }, ...steps]}
          onChange={(v) => set({ current: v === NONE ? null : v })}
        />
      </label>
      <label>
        <span>Striping</span>
        <Picker
          label="Striping"
          value={flow.striping}
          options={STRIPES}
          onChange={(v) => set({ striping: v as ProcessFlowState["striping"] })}
        />
      </label>
    </div>
    <div class="tc-arrow-row">
      <label class="tc-check">
        <Checkbox class="checkbox" checked={flow.numbered} onCheckedChange={(c) => set({ numbered: c === true })}>
          <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
        </Checkbox>
        <span>Numbered steps</span>
      </label>
      <label class="tc-check">
        <Checkbox
          class="checkbox"
          checked={flow.showRowTitles}
          onCheckedChange={(c) => set({ showRowTitles: c === true })}
        >
          <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
        </Checkbox>
        <span>Row titles</span>
      </label>
    </div>
  </section>

  <section class="tc-section">
    <div class="tc-section-row">
      <span class="tc-section-title">Group Bars</span>
      <Button
        class="tc-mini-btn"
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
      <div class="tc-arrow-row">
        <Input
          class="tc-input-sm tc-group-label"
          aria-label="Group label"
          value={group.label}
          onValueChange={(label) => setGroup(idx, { label })}
        />
        <Picker label="Group start" value={group.from} options={steps} onChange={(from) => setGroup(idx, { from })} />
        <span class="tc-muted">→</span>
        <Picker label="Group end" value={group.to} options={steps} onChange={(to) => setGroup(idx, { to })} />
        <Button
          class="tc-del-btn"
          aria-label="Remove group"
          onclick={() => set({ groups: flow.groups.filter((_, i) => i !== idx) })}
        >
          <Trash2 />
        </Button>
      </div>
    {/each}
    <div class="tc-muted">Overlapping groups stack in lanes above the steps. Edit steps and rows in Data.</div>
  </section>

  <section class="tc-section">
    <span class="tc-section-title">Duplicate</span>
    <div class="tc-arrow-row">
      <Picker label="Step to duplicate" value={pickedStep} options={steps} onChange={(v) => (stepPick = v)} />
      <Button class="tc-mini-btn" onclick={() => onCommit(duplicateStep(flow, pickedStep))}>
        <Copy /> Step to the right
      </Button>
    </div>
    <div class="tc-arrow-row">
      <Picker label="Row to duplicate" value={pickedRow} options={rows} onChange={(v) => (rowPick = v)} />
      <Button class="tc-mini-btn" onclick={() => onCommit(duplicateRow(flow, Number(pickedRow)))}>
        <Copy /> Row below
      </Button>
    </div>
  </section>

  <section class="tc-section">
    <div class="tc-section-row">
      <span class="tc-section-title">Text Boxes</span>
      <Button class="tc-mini-btn" onclick={addCell}><Plus /> Text box</Button>
    </div>
    {#each cells as cell, idx (idx)}
      <div class="tc-arrow-row">
        <Picker label="Text box row" value={cell.row} options={rowTitles} onChange={(row) => setCell(idx, { row })} />
        <Picker label="Text box start" value={cell.from} options={steps} onChange={(from) => setCell(idx, { from })} />
        <span class="tc-muted">→</span>
        <Picker label="Text box end" value={cell.to} options={steps} onChange={(to) => setCell(idx, { to })} />
        <Button class="tc-del-btn" aria-label="Remove text box" onclick={() => set({ cells: cells.filter((_, i) => i !== idx) })}>
          <Trash2 />
        </Button>
      </div>
      <div class="tc-arrow-row">
        <Picker
          label="Text box fill"
          value={cell.fill ?? "none"}
          options={FILLS}
          onChange={(fill) => setCell(idx, { fill: fill as CellFill })}
        />
        <label class="tc-check">
          <Checkbox class="checkbox" checked={cell.bold ?? false} onCheckedChange={(c) => setCell(idx, { bold: c === true })}>
            <CheckboxIndicator class="checkbox-mark"><Check aria-hidden="true" /></CheckboxIndicator>
          </Checkbox>
          <span>Bold</span>
        </label>
      </div>
    {/each}
    <div class="tc-muted">A text box spans its steps in one row and shows the first step's text; the other cells under it are hidden.</div>
  </section>
</div>
