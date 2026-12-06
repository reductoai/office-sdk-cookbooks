import * as z from "zod";
import { type LabelSpec, type Segment, centre, nearestIn } from "../chart/index.ts";
/** Per-label edits: typed-over text, removed labels, a cell's own number format, and moved labels. */
export const LabelOverride = z.strictObject({
  /** The series name, or "total" for a column total; omitted on charts with one value per category. */
  series: z.string().optional(),
  category: z.string(),
  /** Which label: a value (default) or the category's caption under the axis. */
  on: z.enum(["value", "category"]).optional(),
  /** Manual text in place of the linked value, shown until restored. */
  text: z.string().optional(),
  /** Remove the label (Delete on one label). */
  hidden: z.boolean().optional(),
  /** Number format of this cell only. */
  decimals: z.number().optional(),
  prefix: z.string().optional(),
  suffix: z.string().optional(),
  /** Manual offset in points from the automatic position. */
  dx: z.number().optional(),
  dy: z.number().optional(),
  /** Draw a leader line from the label back to its automatic spot. */
  leader: z.boolean().optional(),
  /** A segment label dragged outside its column: above its top or below its bottom, with a short leader. */
  placement: z.enum(["above", "below"]).optional(),
});
export type LabelOverride = z.infer<typeof LabelOverride>;

/** The overrides that name a label, merged in list order. */
export function findOverride(
  list: LabelOverride[] | undefined,
  series: string | undefined,
  category: string,
  on: "value" | "category" = "value",
): LabelOverride | undefined {
  const hits = (list ?? []).filter(
    (o) =>
      o.category === category &&
      (o.on ?? "value") === on &&
      (on === "category" || (o.series ?? undefined) === (series ?? undefined)),
  );
  return hits.length ? Object.assign({}, ...hits) : undefined;
}

/** Restore Linked Value: drops the typed text, keeping the label's format and position. */
export function restoreLabel<S extends { labels?: LabelOverride[] }>(
  state: S,
  series: string | undefined,
  category: string,
): S {
  const labels = (state.labels ?? [])
    .map((o) => (o.category === category && o.series === series ? { ...o, text: undefined } : o))
    .filter((o) =>
      Object.entries(o).some(([k, v]) => v !== undefined && k !== "series" && k !== "category"),
    );
  return { ...state, labels };
}

/** Sets or replaces one label's override. */
export function setLabel<S extends { labels?: LabelOverride[] }>(state: S, o: LabelOverride): S {
  const rest = (state.labels ?? []).filter(
    (x) => !(x.category === o.category && x.series === o.series),
  );
  const prev = findOverride(state.labels, o.series, o.category);
  return { ...state, labels: [...rest, { ...prev, ...o }] };
}

/** A label's override applied to its spec: hidden labels are left out, a moved label is fixed (on a leader if asked). */
export function withOverride(spec: LabelSpec, o: LabelOverride | undefined): LabelSpec[] {
  if (o?.hidden) return [];
  const first = spec.candidates[0];
  if (!first || !(o?.dx || o?.dy)) return [spec];
  const box = { ...first.box, left: first.box.left + (o.dx ?? 0), top: first.box.top + (o.dy ?? 0) };
  const leader: Segment | undefined = o.leader ? [centre(first.box), nearestIn(box, centre(first.box))] : undefined;
  return [{ ...spec, fixed: { ...first, box, leader, onOwn: true } }];
}
