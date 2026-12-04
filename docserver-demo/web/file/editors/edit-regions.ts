/**
 * Dirty body blocks (`BashExec.dirtyBlocks`) as page-ratio regions, which survive zoom without relayout.
 */
import type { EditorModel } from "@reductoai/docx-editor";

type LayoutDocument = NonNullable<EditorModel["ir"]>;

export type EditRegion = {
  pageIndex: number;
  x: number;
  y: number;
  w: number;
  h: number;
};

const MAX_REGIONS = 24;

type Box = { x0: number; y0: number; x1: number; y1: number };

export function editRegions(ir: LayoutDocument, dirtyBlocks: number[]): EditRegion[] {
  const dirty = new Set(dirtyBlocks);
  if (dirty.size === 0) return [];
  const regions: EditRegion[] = [];
  const pages = ir.pages ?? [];
  for (let pageIndex = 0; pageIndex < pages.length; pageIndex++) {
    const page = pages[pageIndex];
    const boxes = new Map<number, Box>();
    for (const line of page.lines ?? []) {
      if (line.story) continue;
      const bodyIndex = line.source?.bodyIndex ?? line.runs[0]?.source?.bodyIndex;
      if (bodyIndex === undefined || !dirty.has(bodyIndex)) continue;
      merge(boxes, bodyIndex, line.x, line.y, line.w, line.h);
    }
    for (const table of page.tables ?? []) {
      if (table.story || !dirty.has(table.bodyIndex)) continue;
      merge(boxes, table.bodyIndex, table.bbox.x, table.bbox.y, table.bbox.w, table.bbox.h);
    }
    const width = Math.max(1, page.width);
    const height = Math.max(1, page.height);
    for (const box of [...boxes.values()].sort((a, b) => a.y0 - b.y0)) {
      regions.push({
        pageIndex,
        x: box.x0 / width,
        y: box.y0 / height,
        w: Math.max(0, box.x1 - box.x0) / width,
        h: Math.max(0, box.y1 - box.y0) / height,
      });
    }
    if (regions.length >= MAX_REGIONS) break;
  }
  return regions.slice(0, MAX_REGIONS);
}

function merge(boxes: Map<number, Box>, key: number, x: number, y: number, w: number, h: number) {
  const box = boxes.get(key);
  if (!box) {
    boxes.set(key, { x0: x, y0: y, x1: x + w, y1: y + h });
    return;
  }
  box.x0 = Math.min(box.x0, x);
  box.y0 = Math.min(box.y0, y);
  box.x1 = Math.max(box.x1, x + w);
  box.y1 = Math.max(box.y1, y + h);
}
