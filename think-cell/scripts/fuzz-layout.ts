// Perturbs every demo component, lays the variants out with the native engine and reports text defects.
// node --import vite-plus/register scripts/fuzz-layout.ts [runs] [case substring] [variant to dump]
import "./harness/license.ts";
import { writeFileSync } from "node:fs";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { cases, reseed } from "./harness/cases.ts";
import { layoutPages } from "./harness/engine.ts";
import { checkPage, droppedWithRoom, readPage, type Issue } from "./harness/ir.ts";
import { dropTrace } from "../src/core/components/shared.ts";

const N = Number(process.argv[2] ?? 60);
const only = process.argv[3];
const dump = process.argv[4] === undefined ? -1 : Number(process.argv[4]);
/** Kinds that are reported but do not count as defects. */
const INFO = new Set(["text/gridline", "shrunk-text"]);
const MARGIN = 60;
const BATCH = 40;

const summary: Record<string, Record<string, number>> = {};
const examples: Record<string, string[]> = {};
const bump = (c: string, k: string, ex: string) => {
  (summary[c] ??= {})[k] = (summary[c]![k] ?? 0) + 1;
  const list = (examples[`${c}/${k}`] ??= []);
  if (list.length < Number(process.env.FUZZ_EXAMPLES ?? 4)) list.push(ex);
};

for (const c of cases) {
  const exact = cases.some((x) => x.name === only);
  if (only && (exact ? c.name !== only : !c.name.includes(only))) continue;
  for (let start = 0; start < N; start += BATCH) {
    const deck = await PowerPointPresentation.create();
    deck.pageSetup.slideWidth = 1800;
    deck.pageSetup.slideHeight = 1000;
    const blank = deck.slideMasters.items[0]!.layouts.items.find((l) => l.name === "Blank")!;
    const states: any[] = [];
    for (let i = start; i < Math.min(N, start + BATCH); i++) {
      reseed(i * 7919 + c.name.length * 31 + 1);
      const s = i === 0 ? structuredClone(c.base) : c.mutate(structuredClone(c.base));
      const slide = deck.slides.add({ layoutId: blank.id });
      let natural: number | undefined;
      dropTrace.on = true;
      dropTrace.items = [];
      try {
        // A component that grows with its text (process flow) returns its natural bottom.
        natural = (c.render(slide, s) as { bottom?: number } | undefined)?.bottom;
      } catch (e) {
        bump(c.name, "throw", `#${i} ${(e as Error).message}`);
        states.push(null);
        continue;
      }
      // Room around the frame, so overflow lands on the slide.
      for (const sh of slide.shapes.items) ((sh.left += MARGIN), (sh.top += MARGIN));
      states.push({ i, s, h: Math.max(s.heightPt, natural ?? 0), dropped: dropTrace.items });
    }
    const pages = await layoutPages(await deck.toBytes());
    const shot = states.findIndex((st) => st?.i === dump);
    if (shot >= 0) {
      const [png] = await deck.toPng({ pages: [shot], scale: 1.5 });
      writeFileSync("/tmp/fuzz-dump.png", png!.png);
    }
    for (const [k, st] of states.entries()) {
      if (!st) continue;
      const page = readPage(pages[k], { x: MARGIN, y: MARGIN });
      const frame = { left: 0, top: 0, width: st.s.widthPt, height: st.h };
      const issues: Issue[] = [
        ...checkPage(page, { frame, fontSize: st.s.fontSize ?? 14 }),
        ...droppedWithRoom(page, st.dropped, frame),
      ];
      if (st.i === dump) {
        console.log(JSON.stringify(st.s));
        for (const t of page.texts)
          console.log(
            JSON.stringify(t.text),
            t.size,
            JSON.stringify(t.box, (_k, v) => (typeof v === "number" ? Math.round(v) : v)),
          );
        for (const x of issues) console.log(x.kind, x.detail);
      }
      for (const kind of new Set(issues.map((x) => x.kind)))
        bump(c.name, kind, `#${st.i} ${issues.find((x) => x.kind === kind)!.detail}`);
    }
  }
}
console.log(`runs per case: ${N}`);
const KINDS = [
  "text/text",
  "word-break",
  "low-contrast",
  "text/stroke",
  "tiny-text",
  "outside-frame",
  "throw",
  "shrunk-text",
  "text/gridline",
  "dropped-label",
];
console.table(
  Object.fromEntries(
    Object.entries(summary).map(([c, row]) => [
      c,
      Object.fromEntries(KINDS.map((k) => [k, row[k] ?? ""])),
    ]),
  ),
);
for (const [k, v] of Object.entries(examples))
  if (!INFO.has(k.split("/").slice(1).join("/"))) console.log(k, "\n  " + v.join("\n  "));
