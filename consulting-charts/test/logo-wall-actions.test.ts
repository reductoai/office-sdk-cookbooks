import "./support/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import * as core from "../src/core/index.ts";
import { DEFAULT_LOGO_WALL } from "../src/core/components/logo-wall.ts";

const errors = (state: any) => {
  const r = core.validateChartSpec({ kind: "logoWall", state });
  return r.ok ? [] : r.errors;
};

test("the logo wall sample validates", () => {
  assert.deepEqual(errors(DEFAULT_LOGO_WALL), []);
});

test("a logo wall needs a group, names once, highlights on the wall and a whole perRow", () => {
  assert.ok(errors({ groups: [] }).length > 0);
  const twice = errors({ groups: [{ label: "A", logos: ["Lumora"] }, { label: "B", logos: ["Lumora"] }] });
  assert.deepEqual(twice, ['logoWall logo "Lumora" appears more than once; a name appears once on the wall.']);
  const e = errors({ ...DEFAULT_LOGO_WALL, highlight: ["Kestrel Grup"] });
  assert.equal(e.length, 1);
  assert.match(e[0]!, /highlight "Kestrel Grup" is not a logo on the wall. Did you mean "Kestrel Group"\?/);
  assert.match(errors({ ...DEFAULT_LOGO_WALL, perRow: 2.5 })[0]!, /perRow is 2.5; use a whole number of at least 1/);
  assert.equal(errors({ ...DEFAULT_LOGO_WALL, perRow: 0 }).length, 1);
});

test("Insert a logo wall, read it back and update it: its boxes are shapes named after their logos", async () => {
  const deck = await core.ChartDeck.create({});
  await deck.addSlide({ title: "Players" }).addLogoWall({ groups: [{ label: "Banks", logos: ["Quillbank", "Ferro Trust"] }], highlight: ["Ferro Trust"] });
  const opened = await PowerPointPresentation.fromBytes(await deck.toBytes());
  const [c] = core.readCharts(opened);
  assert.equal(c!.kind, "logoWall");
  await core.updateChart(opened, c!.id, { groups: [{ label: "Banks", logos: ["Quillbank", "Ferro Trust", "Ashgrove Bank"] }] });
  const after = await PowerPointPresentation.fromBytes(await opened.toBytes());
  // The element is one group; a script finds a logo's box by name inside it.
  const names = after.slides.items.flatMap((s) => s.shapes.items.flatMap((x) => (x.type === "Group" ? x.group.shapes.items.map((y) => y.name) : [x.name])));
  for (const n of ["Quillbank", "Ferro Trust", "Ashgrove Bank"]) assert.ok(names.includes(n), n);
  assert.equal(core.readCharts(after).length, 1);
});
