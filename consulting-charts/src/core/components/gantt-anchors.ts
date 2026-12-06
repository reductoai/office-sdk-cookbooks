// Gantt endpoint anchors: an item's start or end pinned to another item's edge follows it when it moves.
import { dayIso as isoOf, parseDay as parseIsoDate } from "../chart/scale.ts";
import type { GanttItem, GanttRow } from "./gantt.ts";

type Edge = { row: number; item: number; side: "start" | "end" };

/** The item an edge reference names: `row:N:K` (row N, item K, 0 = the row's own) or a task name no other row has. */
export function anchorTarget(rows: readonly GanttRow[], ref: string): Edge | undefined {
  const cut = ref.lastIndexOf("|");
  const id = cut < 0 ? ref : ref.slice(0, cut);
  const side = cut >= 0 && ref.slice(cut + 1) === "start" ? "start" : "end";
  const m = /^row:(\d+):(\d+)$/.exec(id);
  if (m) {
    const [row, item] = [Number(m[1]), Number(m[2])];
    return itemOf(rows, row, item) ? { row, item, side } : undefined;
  }
  const hits = rows.flatMap((r, i) => (r.task === id ? [i] : []));
  return hits.length === 1 ? { row: hits[0]!, item: 0, side } : undefined;
}

function itemOf<T extends GanttItem>(
  rows: readonly (GanttRow & { items?: T[] })[],
  row: number,
  item: number,
) {
  const r = rows[row];
  return item === 0 ? r : r?.items?.[item - 1];
}

/** Every anchor reference in the rows that names no item, as `rows[i]...anchor.start` paths with the reference. */
export function badAnchors(rows: readonly GanttRow[]): string[] {
  return rows.flatMap((r, i) =>
    [r, ...(r.items ?? [])].flatMap((it, k) =>
      (["start", "end"] as const).flatMap((side) => {
        const ref = it.anchor?.[side];
        if (ref === undefined || anchorTarget(rows, ref)) return [];
        const at = k === 0 ? `rows[${i}]` : `rows[${i}].items[${k - 1}]`;
        return [`${at}.anchor.${side} "${ref}"`];
      }),
    ),
  );
}

/** Rows with every anchored edge moved to the date of the edge it follows; a cycle keeps its own dates. */
export function resolveAnchors(rows: GanttRow[]): GanttRow[] {
  const out = rows.map((r) => ({
    ...r,
    ...(r.items ? { items: r.items.map((i) => ({ ...i })) } : {}),
  }));
  const done = new Set<string>();
  const dateAt = (ref: string, seen: Set<string>): string | undefined => {
    const t = anchorTarget(out, ref);
    const key = t && `${t.row}:${t.item}`;
    if (!t || seen.has(key!)) return undefined;
    const it = settle(t.row, t.item, new Set(seen).add(key!));
    const ms = parseIsoDate(t.side === "start" ? it.start : (it.end ?? it.start));
    return Number.isFinite(ms) ? isoOf(ms) : undefined;
  };
  const settle = (row: number, item: number, seen: Set<string>): GanttItem => {
    const it = itemOf(out, row, item)!;
    const key = `${row}:${item}`;
    if (done.has(key) || !it.anchor) return it;
    done.add(key);
    const start = it.anchor.start ? dateAt(it.anchor.start, seen) : undefined;
    const end = it.anchor.end ? dateAt(it.anchor.end, seen) : undefined;
    if (start) it.start = start;
    if (it.kind === "milestone") it.end = undefined;
    else if (end) it.end = end;
    return it;
  };
  out.forEach((r, i) =>
    [r, ...(r.items ?? [])].forEach((_, k) => settle(i, k, new Set([`${i}:${k}`]))),
  );
  return out;
}
