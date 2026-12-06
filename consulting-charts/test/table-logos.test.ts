import assert from "node:assert/strict";
import { test } from "node:test";
import { type TableState, tableScene } from "../src/core/components/table.ts";
import { flatten, texts, type Mark } from "../src/core/chart/scene.ts";

const state: TableState = {
  widthPt: 420,
  heightPt: 300,
  accentColor: "#000000",
  barColor: "#D9D9D9",
  columns: [
    { header: "Segment", kind: "text" },
    { header: "Key examples", kind: "logos" },
  ],
  rows: [
    ["Payments", "Orinoco Pay\nHalcyon Ledger\nFerro & Finch\nAshgrove\nLumora"],
    ["Data", "Vireo Data"],
  ],
};

test("a logos cell draws one named placeholder per line, flowing left to right and wrapping in its cell", () => {
  const sc = tableScene(state);
  const boxes = flatten(sc.marks).filter((m): m is Extract<Mark, { kind: "rect" }> => m.kind === "rect" && m.role === "logo");
  assert.deepEqual(boxes.map((b) => b.name), ["Orinoco Pay", "Halcyon Ledger", "Ferro & Finch", "Ashgrove", "Lumora", "Vireo Data"]);
  for (const b of boxes) assert.ok(Math.abs(b.rect.width - boxes[0]!.rect.width) < 1e-6 && Math.abs(b.rect.height - boxes[0]!.rect.height) < 1e-6);
  const first = boxes.slice(0, 5).map((b) => b.rect);
  assert.ok(first[1]!.left > first[0]!.left && first[1]!.top === first[0]!.top, "left to right");
  assert.ok(first.some((r) => r.top > first[0]!.top), "wraps to a second row");
  for (const r of first) assert.ok(r.left + r.width <= state.widthPt + 1e-6);
  const names = texts(sc).filter((t) => t.role.startsWith("logo-name"));
  assert.equal(names.length, 6);
  assert.equal(new Set(names.map((t) => t.style.size)).size, 1, "one size for the column");
  assert.equal(sc.dropped.length, 0);
});
