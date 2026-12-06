import assert from "node:assert/strict";
import { test } from "node:test";
import { agendaLayout, DEFAULT_AGENDA } from "../src/core/components/agenda.ts";

const slide = { ...DEFAULT_AGENDA, widthPt: 960, heightPt: 540 };
const near = (a: number, b: number) => assert.ok(Math.abs(a - b) < 0.01, `${a} vs ${b}`);

test("an agenda list spans its frame by default", () => {
  const l = agendaLayout({ ...slide, chapters: [{ title: "Scope", level: 0 }], current: null });
  near(l.width, slide.widthPt);
  near(l.left, 0);
  assert.equal(l.fs, 28);
});

test("a fitted agenda list is as wide as its longest label and centred on the slide", () => {
  const fitted = { ...slide, listWidth: "fit" as const };
  const short = agendaLayout({ ...fitted, chapters: [{ title: "Scope", level: 0 }], current: null });
  const l = agendaLayout({
    ...fitted,
    chapters: [
      { title: "Scope", level: 0 },
      { title: "Results and implications", level: 0 },
    ],
    current: "Scope",
  });
  assert.ok(l.width > short.width);
  near(l.left * 2 + l.width, slide.widthPt);
  const last = l.rows.at(-1)!;
  near(l.rows[0]!.top + last.top + last.height, slide.heightPt);
  assert.equal(l.fs, 28);
});

test("a locked agenda width wraps a long label and keeps the list centred", () => {
  const l = agendaLayout({
    ...slide,
    listWidth: 173.2,
    chapters: [
      { title: "Findings across the comparative regional analysis", level: 0 },
      { title: "Scope", level: 0 },
    ],
    current: null,
  });
  near(l.width, 173.2);
  assert.ok(l.rows[0]!.height > 3 * l.rows[1]!.height);
});

test("a list too tall for its box takes a smaller font", () => {
  const chapters = Array.from({ length: 12 }, (_, i) => ({ title: `Chapter ${i + 1}`, level: 0 }));
  const l = agendaLayout({ ...slide, heightPt: 300, chapters, current: null });
  assert.ok(l.fs < 28);
  assert.ok(l.rows.at(-1)!.top + l.rows.at(-1)!.height <= 300);
});

test("a list sized to its own longest label still fits at that size", () => {
  const chapters = ["Market", "Delivery plan", "Financials", "P&L bridge", "Sensitivities", "Income flows", "Competitive position"]
    .map((title, i) => ({ title, level: i >= 3 && i <= 5 ? 1 : 0 }));
  for (const current of ["Market", "Financials", "Competitive position"]) {
    const L = agendaLayout({ ...DEFAULT_AGENDA, listWidth: "fit", widthPt: 640, heightPt: 400, chapters, current });
    assert.ok(L.fits && L.fs > 20, `${current}: ${L.fs}pt`);
  }
});
