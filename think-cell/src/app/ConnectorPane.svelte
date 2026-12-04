<script lang="ts">
  import type { ComponentInfo } from "@reductoai/pptx/editor";
  import {
    connectPoints,
    type ConnectorArrows,
    type ConnectorDash,
    type ConnectorEnd,
    type ConnectorRoute,
    type ConnectorState,
  } from "../core/components/index.ts";
  import Picker from "./Picker.svelte";

  let {
    connector,
    elements,
    onCommit,
  }: {
    connector: ConnectorState;
    elements: { info: ComponentInfo; name: string }[];
    onCommit: (next: ConnectorState) => void;
  } = $props();

  const ROUTES = [
    { value: "straight", label: "Straight" },
    { value: "horizontal", label: "Right angle, across first" },
    { value: "vertical", label: "Right angle, down first" },
  ];
  const ARROWS = [
    { value: "none", label: "None" },
    { value: "end", label: "At the end" },
    { value: "both", label: "At both ends" },
  ];
  const DASHES = [
    { value: "solid", label: "Solid" },
    { value: "dash", label: "Dashed" },
    { value: "dot", label: "Dotted" },
  ];

  const elementOptions = $derived(elements.map((e) => ({ value: e.info.id, label: e.name })));

  function pointOptions(end: ConnectorEnd) {
    const el = elements.find((e) => e.info.id === end.element);
    return el ? connectPoints(el.info.type, el.info.state).map((p) => ({ value: p.id, label: p.label })) : [];
  }

  /** A new element keeps the point when it has one of that name, else takes the box point facing the other end. */
  function setElement(side: "from" | "to", id: string) {
    const el = elements.find((e) => e.info.id === id);
    if (!el) return;
    const ids = connectPoints(el.info.type, el.info.state).map((p) => p.id);
    const keep = connector[side].point;
    const point = ids.includes(keep) ? keep : side === "from" ? "box:r" : "box:l";
    onCommit({ ...connector, [side]: { element: id, point } });
  }
</script>

<div class="tc-stack">
  {#each [["from", "Start"], ["to", "End"]] as const as [side, title] (side)}
    <section class="tc-section">
      <span class="tc-section-title">{title}</span>
      <div class="tc-arrow-row">
        <span class="tc-muted">Element</span>
        <Picker
          label="{title} element"
          value={connector[side].element}
          options={elementOptions}
          onChange={(v) => setElement(side, v)}
        />
      </div>
      <div class="tc-arrow-row">
        <span class="tc-muted">Point</span>
        <Picker
          label="{title} point"
          value={connector[side].point}
          options={pointOptions(connector[side])}
          onChange={(v) => onCommit({ ...connector, [side]: { ...connector[side], point: v } })}
        />
      </div>
    </section>
  {/each}
  <section class="tc-section">
    <span class="tc-section-title">Line</span>
    <div class="tc-arrow-row">
      <span class="tc-muted">Route</span>
      <Picker
        label="Connector route"
        value={connector.route}
        options={ROUTES}
        onChange={(v) => onCommit({ ...connector, route: v as ConnectorRoute })}
      />
    </div>
    <div class="tc-arrow-row">
      <span class="tc-muted">Arrows</span>
      <Picker
        label="Arrowheads"
        value={connector.arrows}
        options={ARROWS}
        onChange={(v) => onCommit({ ...connector, arrows: v as ConnectorArrows })}
      />
    </div>
    <div class="tc-arrow-row">
      <span class="tc-muted">Style</span>
      <Picker
        label="Line style"
        value={connector.dash}
        options={DASHES}
        onChange={(v) => onCommit({ ...connector, dash: v as ConnectorDash })}
      />
    </div>
    <div class="tc-muted">The connector follows its two points when you move, resize or edit either element.</div>
  </section>
</div>
