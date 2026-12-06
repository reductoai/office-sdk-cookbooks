// Data table rows: a table series' values in rows under the category names, its name left of the plot.
import { type Guide, type LabelSpec, type Mark, type Rect, COLORS, SPACE, STROKE, em, fit, line, sizesFor, lineHeight, rectAt, right } from "../../chart/index.ts";
import { fmtVal } from "../shared.ts";
import type { ColumnData } from "./data.ts";
import type { Laid } from "./frame.ts";

export function dataTable(D: ColumnData, fs: number, room: number) {
  const style = { size: fs };
  const pad = em(fs, SPACE.pad);
  const rowH = lineHeight(fs) + pad;
  // Each role shares one size: the largest step at which all of it fits.
  const oneSize = (items: { text: string; width: number }[]) => {
    const size = sizesFor(fs).find((z) => items.every((it) => fit(it.text, { size: z }, it.width)?.size === z));
    return (it: { text: string; width: number }) => (size === undefined ? fit(it.text, style, it.width) : fit(it.text, { size }, it.width));
  };
  const names = D.tables.map((si) => ({ text: D.series[si]!.name, width: room - pad }));
  const nameFit = oneSize(names);
  const rows = D.tables.map((si, k) => ({ si, name: names[k]!.text, m: nameFit(names[k]!) }));
  const rowsGuide: Guide = { side: "bottom", layer: 1, size: () => (rows.length ? rows.length * rowH : 0) };
  const namesGuide: Guide = { side: "left", size: () => (rows.length ? pad + Math.max(0, ...rows.map((r) => r.m?.width ?? 0)) : 0) };

  /** The rule over the rows and each cell as a fixed-spot label; `slot` is the rows guide's band. */
  const draw = (L: Laid, slot: Rect): { marks: Mark[]; specs: LabelSpec[] } => {
    if (!rows.length) return { marks: [], specs: [] };
    const { plot, b } = L;
    const left = plot.left - namesGuide.size(plot);
    const marks = [line({ x: left, y: slot.top }, { x: right(plot), y: slot.top }, "table-rule", { color: COLORS.hairline, weight: STROKE.leader })];
    const text = (si: number, v: number) => {
      const unit = D.series[si]!.unit;
      return unit ? fmtVal(v, unit.prefix ?? "", unit.suffix ?? "", unit.decimals ?? D.unit.decimals) : D.fmt(v);
    };
    const cellFit = oneSize(rows.flatMap((r) => D.cats.flatMap((c) => (c.values[r.si] == null ? [] : [{ text: text(r.si, c.values[r.si]!), width: b.step - pad }]))));
    const specs = rows.flatMap((r, k) => {
      const top = slot.top + k * rowH + pad / 2;
      const cell = (id: string, text: string, box: (w: number, h: number) => Rect, m: ReturnType<typeof fit>, align: "center" | "right", role = "table-cell"): LabelSpec => ({
        id, text, key: id, role, color: COLORS.ink,
        candidates: m ? [{ box: box(m.width, m.height), text: m, align, cost: 0 }] : [],
      });
      const name = cell(`row${r.si}`, r.name, (w, h) => rectAt(plot.left - pad - w, top, w, h), r.m, "right", "table-name");
      return [name, ...D.cats.flatMap((c, ci) => {
        const v = c.values[r.si];
        if (v == null) return [];
        const t = text(r.si, v);
        return [cell(`row${r.si}c${ci}`, t, (w, h) => rectAt(b.centre(ci) - w / 2, top, w, h), cellFit({ text: t, width: b.step - pad }), "center")];
      })];
    });
    return { marks, specs };
  };
  return { guides: [rowsGuide, namesGuide], draw };
}
