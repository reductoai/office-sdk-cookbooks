import "../scripts/harness/license.ts";
import assert from "node:assert/strict";
import { test } from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import {
  type AgendaState,
  type AgendaStyle,
  DEFAULT_AGENDA,
  agendaLines,
  renderAgenda,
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

test("a split agenda lists only the part its chapter is in, as think-cell's Split Agenda", () => {
  assert.deepEqual(titles("Findings"), ["Findings", "Results"]);
  assert.deepEqual(titles("Scope"), ["Appendix", "Scope"]);
  assert.deepEqual(titles(null, 1), ["Appendix", "Scope"]);
});

test("a hidden chapter shows only on its own slide, as think-cell's crossed eye", () => {
  assert.deepEqual(titles(null), ["Findings", "Results"]);
  assert.deepEqual(titles("Methods"), ["Findings", "Methods", "Results"]);
});

async function shapesFor(style: AgendaStyle) {
  const deck = await PowerPointPresentation.create();
  const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
  const slide = deck.slides.add({ layoutId: blank.id });
  renderAgenda(slide, { ...DEFAULT_AGENDA, chapters, current: "Findings", style });
  return slide.shapes.items.filter((s) => !s.textFrame?.textRange?.text).length;
}

test("agenda styles: boxed fills every line, flat only the current one, plain none", async () => {
  assert.equal(await shapesFor("boxed"), 2);
  assert.equal(await shapesFor("flat"), 1);
  assert.equal(await shapesFor("plain"), 0);
});
