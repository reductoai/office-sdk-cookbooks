import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  DEFAULT_MEKKO,
  columnSegments,
  renderMekko,
  type MekkoState,
} from "../src/core/components/mekko.ts";

const state: MekkoState = { ...DEFAULT_MEKKO, other: { cutoff: 15 } };

test("Other Series folds segments under the cutoff into one segment on top", () => {
  // LATAM [2, 3, 4, 3] of 12: only SMB (33%) clears a 30% cutoff
  const segs = columnSegments({ ...state, other: { cutoff: 30 } }, 3);
  assert.deepEqual(
    segs.map((s) => [s.name, s.val]),
    [
      ["SMB", 4],
      ["Other", 8],
    ],
  );
  assert.equal(columnSegments({ ...state, other: null }, 3).length, 4);
});

test("the Other segment is drawn and named beside the first column", async () => {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderMekko(slide, { ...state, other: { cutoff: 30 } });
  const texts = slide.shapes.items.map((s) => s.textFrame?.textRange.text ?? "");
  assert.ok(texts.includes("Other"));
  // A merged series keeps its name, with a leader to where its segment would be.
  assert.ok(texts.includes("Self-Serve"));
  assert.ok(slide.shapes.items.some((s) => s.type === "Line"));
});

test("Other takes named series in chosen columns only, on top of the column", () => {
  const st: MekkoState = { ...DEFAULT_MEKKO, other: { series: ["SMB"], columns: [0] } };
  assert.deepEqual(
    columnSegments(st, 0).map((s) => s.name),
    ["Self-Serve", "Mid-Market", "Enterprise", "Other"],
  );
  assert.ok(columnSegments(st, 1).every((s) => s.name !== "Other"));
});
