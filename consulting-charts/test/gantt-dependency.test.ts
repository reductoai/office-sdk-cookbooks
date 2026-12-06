import assert from "node:assert/strict";
import { test } from "node:test";
import { connectPoints, DEFAULT_CONNECTOR } from "../src/core/components/index.ts";

const bar = (task: string, start: string, end: string) =>
  ({ workstream: "", task, kind: "bar", start, end }) as const;

test("gantt connect points name every item by row, and by task only when the name is unique", () => {
  const state = {
    rangeStart: "2026-12-01",
    rangeEnd: "2027-01-31",
    rows: [
      {
        ...bar("Label", "2026-12-22", "2026-12-28"),
        items: [{ kind: "milestone", start: "2027-01-10" }],
      },
      bar("Label", "2026-12-01", "2026-12-14"),
      bar("Ship", "2027-01-04", "2027-01-08"),
    ],
  };
  const ids = connectPoints("reducto.gantt", state).map((p) => p.id);
  for (const id of ["row:0:0|start", "row:0:1|end", "row:1:0|end", "row:2:0|start", "Ship|start"])
    assert.ok(ids.includes(id), id);
  assert.ok(!ids.includes("Label|start"));
});

test("a universal connector defaults to a 0.25pt black long dash without arrows", () => {
  const { weight, color, dash, arrows } = DEFAULT_CONNECTOR;
  assert.deepEqual(
    { weight, color, dash, arrows },
    { weight: 0.25, color: "#000000", dash: "lgDash", arrows: "none" },
  );
});
