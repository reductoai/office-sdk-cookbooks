import assert from "node:assert/strict";
import { test } from "node:test";
import {
  type AgendaState,
  type AgendaStyle,
  DEFAULT_AGENDA,
  agendaLines,
  agendaScene,
} from "../src/core/components/agenda.ts";

const chapters: AgendaState["chapters"] = [
  { title: "Findings", level: 0 },
  { title: "Methods", level: 1, hidden: true },
  { title: "Results", level: 1 },
  { title: "Appendix", level: 0, split: true },
  { title: "Scope", level: 1 },
];
const titles = (current: string | null, part?: number) =>
  agendaLines({ ...DEFAULT_AGENDA, chapters, current, part }).map((l) => l.title);

test("a split agenda lists only the part its chapter is in", () => {
  assert.deepEqual(titles("Findings"), ["Findings", "Results"]);
  assert.deepEqual(titles("Scope"), ["Appendix", "Scope"]);
  assert.deepEqual(titles(null, 1), ["Appendix", "Scope"]);
});

test("a hidden chapter shows only on its own slide", () => {
  assert.deepEqual(titles(null), ["Findings", "Results"]);
  assert.deepEqual(titles("Methods"), ["Findings", "Methods", "Results"]);
});

const fills = (style: AgendaStyle) =>
  agendaScene({ ...DEFAULT_AGENDA, chapters, current: "Findings", style }).marks.filter((m) => m.role === "row").length;

test("agenda styles: boxed fills every line, flat only the current one, plain none", () => {
  assert.equal(fills("boxed"), 2);
  assert.equal(fills("flat"), 1);
  assert.equal(fills("plain"), 0);
});
