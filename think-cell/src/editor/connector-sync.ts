import { updateComponent } from "@reductoai/pptx/components";
import {
  componentBox,
  type ComponentInfo,
  type EditorView,
  type SlideObject,
} from "@reductoai/pptx/editor";
import type { ComponentViews, PptxEditorModel } from "@reductoai/pptx-editor";
import {
  DEFAULT_CONNECTOR,
  connectPoints,
  connectorBox,
  connectorComponent,
  type ConnectorState,
} from "../core/components/connector.ts";
import type { Pt } from "../core/components/shared.ts";

type Box = NonNullable<ReturnType<typeof componentBox>>;

/** A slide point of an element's own point, through its box's scale, flips and turn. */
export function toSlide(box: Box, size: { widthPt?: number; heightPt?: number }, p: Pt): Pt {
  const sx = size.widthPt ? box.w / size.widthPt : 1;
  const sy = size.heightPt ? box.h / size.heightPt : 1;
  let dx = p.x * sx - box.w / 2;
  let dy = p.y * sy - box.h / 2;
  if (box.flipH) dx = -dx;
  if (box.flipV) dy = -dy;
  const t = ((box.rotDeg ?? 0) * Math.PI) / 180;
  return {
    x: box.x + box.w / 2 + dx * Math.cos(t) - dy * Math.sin(t),
    y: box.y + box.h / 2 + dx * Math.sin(t) + dy * Math.cos(t),
  };
}

/** Where `point` of element `info` sits on the slide; null when the point or the element is gone. */
export function endAt(
  info: ComponentInfo,
  objects: readonly SlideObject[],
  point: string,
): Pt | null {
  const box = componentBox(objects, info);
  const p = connectPoints(info.type, info.state).find((x) => x.id === point);
  return box && p ? toSlide(box, info.state as { widthPt?: number }, p) : null;
}

export type ConnectorEnds = { info: ComponentInfo; p: Pt; q: Pt };

/** Each connector on the view's slide whose two elements are still there, with its ends on the slide. */
export function connectorEnds(view: EditorView): ConnectorEnds[] {
  const here = view.components.filter((c) => c.slide === view.slide);
  const byId = new Map(here.map((c) => [c.id, c]));
  return here.flatMap((info) => {
    if (info.type !== "reducto.connector") return [];
    const s = info.state as ConnectorState;
    const from = byId.get(s.from.element);
    const to = byId.get(s.to.element);
    const p = from && endAt(from, view.objects, s.from.point);
    const q = to && endAt(to, view.objects, s.to.point);
    return p && q ? [{ info, p, q }] : [];
  });
}

const centre = (b: Box): Pt => ({ x: b.x + b.w / 2, y: b.y + b.h / 2 });

/** The facing box points of two elements: side to side when they sit more apart across than down. */
function facing(a: Box, b: Box): [string, string] {
  const dx = centre(b).x - centre(a).x;
  const dy = centre(b).y - centre(a).y;
  if (Math.abs(dx) >= Math.abs(dy)) return dx >= 0 ? ["box:r", "box:l"] : ["box:l", "box:r"];
  return dy >= 0 ? ["box:b", "box:t"] : ["box:t", "box:b"];
}

/** A new connector from the selected element, else the first, to the nearest other element on the slide. */
export function draftConnector(view: EditorView) {
  const boxed = view.components.flatMap((info) => {
    const box =
      info.slide === view.slide &&
      info.type !== "reducto.connector" &&
      componentBox(view.objects, info);
    return box ? [{ info, box }] : [];
  });
  const sel = view.selection.kind === "objects" ? view.selection.keys[0] : undefined;
  const from =
    boxed.find((c) => sel === c.info.shapeKey || sel?.startsWith(`${c.info.shapeKey}.`)) ??
    boxed[0];
  const dist = (c: { box: Box }) =>
    Math.hypot(centre(c.box).x - centre(from!.box).x, centre(c.box).y - centre(from!.box).y);
  const to = boxed.filter((c) => c !== from).sort((x, y) => dist(x) - dist(y))[0];
  if (!from || !to) return null;
  const [fp, tp] = facing(from.box, to.box);
  const p = endAt(from.info, view.objects, fp)!;
  const q = endAt(to.info, view.objects, tp)!;
  const g = connectorBox(p, q);
  const state: ConnectorState = {
    ...DEFAULT_CONNECTOR,
    from: { element: from.info.id, point: fp },
    to: { element: to.info.id, point: tp },
    widthPt: g.widthPt,
    heightPt: g.heightPt,
    a: g.a,
    b: g.b,
  };
  return { state, left: g.left, top: g.top };
}

export type ConnectorMove = {
  info: ComponentInfo;
  next: ConnectorState;
  left: number;
  top: number;
};

const near = (a: number, b: number) => Math.abs(a - b) < 0.5;

/** The connector's new box and ends; null when it already runs between `p` and `q`. */
export function moveFor(e: ConnectorEnds, objects: readonly SlideObject[]): ConnectorMove | null {
  const s = e.info.state as ConnectorState;
  const g = connectorBox(e.p, e.q);
  const own = componentBox(objects, e.info);
  const same =
    own &&
    near(own.x, g.left) &&
    near(own.y, g.top) &&
    near(s.a.x, g.a.x) &&
    near(s.a.y, g.a.y) &&
    near(s.b.x, g.b.x) &&
    near(s.b.y, g.b.y);
  if (same) return null;
  const next = { ...s, widthPt: g.widthPt, heightPt: g.heightPt, a: g.a, b: g.b };
  return { info: e.info, next, left: g.left, top: g.top };
}

/** Moves and redraws connectors in one undo step: the carrier's place, then its state. */
export async function applyMoves(model: PptxEditorModel, moves: ConnectorMove[]): Promise<void> {
  if (moves.length === 0 || !model.editor) return;
  const deck = model.editor.presentation;
  await model.external(async () => {
    for (const m of moves) {
      const name = `${m.info.type}:${m.info.id}`;
      const shape = deck.slides.getItemAt(m.info.slide).shapes.items.find((x) => x.name === name);
      if (shape) Object.assign(shape, { left: m.left, top: m.top });
      await updateComponent(deck, connectorComponent, m.info.key, m.next);
    }
  });
}

const endsKey = (e: ConnectorEnds) =>
  [e.p.x, e.p.y, e.q.x, e.q.y].map((n) => n.toFixed(1)).join(",");

/**
 * Keeps connectors on their elements' points. Only an edit that moves an end redraws a connector: after undo or
 * redo the ends are only noted, so a turn back through history is never written over.
 */
/** The component whose carrier is selected, if one is. */
function selectedId(view: EditorView): string | undefined {
  const sel =
    view.selection.kind === "objects" && view.selection.keys.length === 1
      ? view.selection.keys[0]
      : undefined;
  return view.components.find((c) => c.slide === view.slide && c.shapeKey === sel)?.id;
}

export function followConnectors(model: PptxEditorModel, views: ComponentViews) {
  const seen = new Map<string, string>();
  let turns = model.historyTurns;
  let busy = false;
  let again = false;
  const sync = async () => {
    if (busy) return void (again = true);
    busy = true;
    try {
      await model.settled();
      const view = model.view;
      if (!view) return;
      const ends = connectorEnds(view);
      const undone = model.historyTurns !== turns;
      turns = model.historyTurns;
      const moved = ends.filter((e) => seen.get(e.info.id) !== endsKey(e));
      for (const e of ends) seen.set(e.info.id, endsKey(e));
      if (undone) return;
      const moves = moved.flatMap((e) => moveFor(e, view.objects) ?? []);
      if (moves.length === 0) return;
      const keep = selectedId(view);
      await applyMoves(model, moves);
      // Redrawing a carrier drops the selection; a selected connector stays selected.
      const back = moves.some((m) => m.info.id === keep) && views.list().find((c) => c.id === keep);
      if (back) views.select(back);
    } finally {
      busy = false;
      if (again) {
        again = false;
        void sync();
      }
    }
  };
  return sync;
}
