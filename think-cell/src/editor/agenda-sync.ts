import type { ComponentInfo } from "@reductoai/pptx/editor";
import type { ComponentViews, PptxEditorModel } from "@reductoai/pptx-editor";
import type { AgendaChapter, AgendaState } from "../core/components/index.ts";

/** An agenda slide: where it is and the chapter it highlights. */
export type Anchor = { slide: number; current: string };

export type ChapterDiff = {
  renamed: Map<string, string>;
  removed: Set<string>;
  added: string[];
};

/** Index pairs of the longest common subsequence of two title lists. */
function commonTitles(x: string[], y: string[]): [number, number][] {
  const len = x.map(() => Array<number>(y.length + 1).fill(0));
  len.push(Array<number>(y.length + 1).fill(0));
  for (let i = x.length - 1; i >= 0; i--)
    for (let j = y.length - 1; j >= 0; j--)
      len[i]![j] =
        x[i] === y[j] ? len[i + 1]![j + 1]! + 1 : Math.max(len[i + 1]![j]!, len[i]![j + 1]!);
  const pairs: [number, number][] = [];
  for (let i = 0, j = 0; i < x.length && j < y.length;) {
    if (x[i] === y[j]) pairs.push([i++, j++]);
    else if (len[i + 1]![j]! >= len[i]![j + 1]!) i++;
    else j++;
  }
  return pairs;
}

/**
 * Unchanged titles anchor the two lists; in each gap between anchors, old and new titles pair up in order as
 * renames; titles left on both sides still pair in order. A pure reorder renames nothing.
 */
export function diffChapters(prev: AgendaChapter[], next: AgendaChapter[]): ChapterDiff {
  const x = prev.map((c) => c.title);
  const y = next.map((c) => c.title);
  const kept = new Set(y.filter((t) => x.includes(t)));
  const renamed = new Map<string, string>();
  const removed = new Set<string>();
  const added: string[] = [];
  const anchors = [...commonTitles(x, y), [x.length, y.length] as [number, number]];
  let pi = 0;
  let pj = 0;
  for (const [ai, aj] of anchors) {
    const old = x.slice(pi, ai).filter((t) => !kept.has(t));
    const fresh = y.slice(pj, aj).filter((t) => !x.includes(t));
    old.forEach((t, k) => (k < fresh.length ? renamed.set(t, fresh[k]!) : removed.add(t)));
    added.push(...fresh.slice(old.length));
    pi = ai + 1;
    pj = aj + 1;
  }
  const spare = [...removed];
  spare.slice(0, added.length).forEach((t, k) => {
    renamed.set(t, added[k]!);
    removed.delete(t);
  });
  return { renamed, removed, added: added.slice(spare.length) };
}

/** A copy's state under the new list: a renamed chapter stays current, a removed one leaves none. */
export function relinkCopy(copy: AgendaState, diff: ChapterDiff, next: AgendaState): AgendaState {
  const cur = copy.current;
  const current =
    cur === null ? null : (diff.renamed.get(cur) ?? (diff.removed.has(cur) ? null : cur));
  return { ...copy, chapters: next.chapters, datasheet: next.datasheet, current };
}

/** Where a new agenda slide for `title` goes: before the next chapter that has a slide, else at the end. */
export function insertAt(
  chapters: AgendaChapter[],
  anchors: Anchor[],
  title: string,
  count: number,
): number {
  const rank = chapters.findIndex((c) => c.title === title);
  const later = anchors.filter((a) => chapters.findIndex((c) => c.title === a.current) > rank);
  return later.length ? Math.min(...later.map((a) => a.slide)) : count;
}

/** The slide order that puts each chapter's section (its agenda slide up to the next one) in chapter order. */
export function sectionOrder(
  chapters: AgendaChapter[],
  anchors: Anchor[],
  count: number,
): number[] {
  const rank = (t: string) => chapters.findIndex((c) => c.title === t);
  const sorted = [...anchors].sort((a, b) => a.slide - b.slide);
  if (sorted.length === 0) return [...Array(count).keys()];
  const head = [...Array(sorted[0]!.slide).keys()];
  const sections = sorted.map((a, i) => ({
    rank: rank(a.current),
    slides: [...Array((sorted[i + 1]?.slide ?? count) - a.slide).keys()].map((k) => a.slide + k),
  }));
  sections.sort((a, b) => a.rank - b.rank);
  return [...head, ...sections.flatMap((s) => s.slides)];
}

/** `moveSlide` steps that turn the deck order into `order` (old indices in their new places). */
export function movesFor(order: number[]): { from: number; to: number }[] {
  const now = [...order.keys()];
  const moves: { from: number; to: number }[] = [];
  order.forEach((want, to) => {
    const from = now.indexOf(want);
    if (from === to) return;
    moves.push({ from, to });
    now.splice(to, 0, ...now.splice(from, 1));
  });
  return moves;
}

/** think-cell hides a chapter's agenda slide when its first subchapter's agenda slide comes right after. */
export function hiddenAnchors(chapters: AgendaChapter[], anchors: Anchor[]): Set<number> {
  const sorted = [...anchors].sort((a, b) => a.slide - b.slide);
  const hidden = new Set<number>();
  sorted.forEach((a, i) => {
    const next = sorted[i + 1];
    const at = chapters.findIndex((c) => c.title === a.current);
    const child = chapters[at + 1];
    if (!next || next.slide !== a.slide + 1 || !child) return;
    if (child.level > chapters[at]!.level && next.current === child.title) hidden.add(a.slide);
  });
  return hidden;
}

type Deck = { model: PptxEditorModel; views: ComponentViews };

const copiesOf = (d: Deck, id: string) =>
  d.views
    .list()
    .filter((c) => c.type === "reducto.agenda" && (c.state as AgendaState).agendaId === id);

function anchorsOf(d: Deck, id: string): Anchor[] {
  return copiesOf(d, id).flatMap((c) => {
    const cur = (c.state as AgendaState).current;
    return cur === null ? [] : [{ slide: c.slide, current: cur }];
  });
}

const slideCount = (d: Deck) => d.model.view?.slides.length ?? 0;

/** Duplicates an agenda slide, then moves the copy to its chapter's place; `moveSlide` removes, then inserts. */
async function addChapterSlide(d: Deck, id: string, title: string): Promise<void> {
  const template = copiesOf(d, id)[0];
  if (!template) return;
  const chapters = (template.state as AgendaState).chapters;
  const to = insertAt(chapters, anchorsOf(d, id), title, slideCount(d));
  await d.model.run({ type: "duplicateSlide", slide: template.slide });
  const from = template.slide + 1;
  if (from !== to) await d.model.run({ type: "moveSlide", from, to });
  const fresh = copiesOf(d, id).find((c) => c.slide === to);
  if (fresh) await d.views.commit(fresh.key, { ...(fresh.state as AgendaState), current: title });
}

async function deleteSlides(d: Deck, slides: number[]) {
  for (const slide of [...slides].sort((x, y) => y - x))
    if (slideCount(d) > 1) await d.model.run({ type: "deleteSlide", slide });
}

async function orderSections(d: Deck, id: string, chapters: AgendaChapter[]) {
  for (const m of movesFor(sectionOrder(chapters, anchorsOf(d, id), slideCount(d))))
    await d.model.run({ type: "moveSlide", from: m.from, to: m.to });
}

async function syncHidden(d: Deck, id: string, chapters: AgendaChapter[]) {
  const anchors = anchorsOf(d, id);
  const hidden = hiddenAnchors(chapters, anchors);
  for (const a of anchors) {
    const want = hidden.has(a.slide);
    if (d.model.view?.slides[a.slide]?.hidden !== want)
      await d.model.run({ type: "hideSlide", slide: a.slide, hidden: want });
  }
}

/**
 * One chapter list, many slides (think-cell): every copy takes the new list, a removed chapter loses its
 * agenda slide, a new one gains one, and sections follow the chapter order.
 */
export async function applyAgendaEdit(
  d: Deck,
  source: ComponentInfo,
  next: AgendaState,
  files?: Record<string, Uint8Array>,
): Promise<void> {
  const prev = source.state as AgendaState;
  const diff = diffChapters(prev.chapters, next.chapters);
  const id = next.agendaId;
  const orphans: number[] = [];
  await d.views.commit(source.key, relinkCopy(next, diff, next), files ? { files } : {});
  for (const c of copiesOf(d, id)) {
    if (c.key === source.key) continue;
    const copy = c.state as AgendaState;
    const linked = relinkCopy(copy, diff, next);
    if (copy.current !== null && linked.current === null) orphans.push(c.slide);
    if (JSON.stringify(linked) !== JSON.stringify(copy)) await d.views.commit(c.key, linked);
  }
  await deleteSlides(d, orphans);
  for (const title of diff.added) await addChapterSlide(d, id, title);
  await orderSections(d, id, next.chapters);
  await syncHidden(d, id, next.chapters);
  await backTo(d, source.id);
}

async function backTo(d: Deck, componentId: string) {
  const home = d.views.list().find((c) => c.id === componentId);
  if (home && d.model.view?.slide !== home.slide)
    await d.model.run({ type: "goToSlide", slide: home.slide });
}

/** Agenda > create the missing chapter slides, then order and hide them as think-cell does. */
export async function createChapterSlides(
  d: Deck,
  source: ComponentInfo,
  levels: number,
): Promise<number> {
  const agenda = source.state as AgendaState;
  const id = agenda.agendaId;
  const have = new Set(anchorsOf(d, id).map((a) => a.current));
  const missing = agenda.chapters.filter((c) => c.level < levels && !have.has(c.title));
  for (const c of missing) await addChapterSlide(d, id, c.title);
  await orderSections(d, id, agenda.chapters);
  await syncHidden(d, id, agenda.chapters);
  await backTo(d, source.id);
  return missing.length;
}
