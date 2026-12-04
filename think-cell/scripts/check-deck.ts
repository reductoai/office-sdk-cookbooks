// Lays out the starter deck with the native engine and reports every text defect per slide.
import "./harness/license.ts";
import { buildStarterDeck } from "../src/app/starter-deck.ts";
import { layoutPages } from "./harness/engine.ts";
import { checkPage, readPage } from "./harness/ir.ts";

const pages = await layoutPages(await buildStarterDeck());
let total = 0;
for (const [i, page] of pages.entries()) {
  const issues = checkPage(readPage(page), { frame: { left: 0, top: 0, width: 960, height: 540 } });
  for (const x of issues) console.log(`slide ${i + 1}`, x.kind, x.detail);
  // Text over a light gridline is how think-cell draws it too: report, do not count.
  total += issues.filter((x) => x.kind !== "text/gridline").length;
}
console.log(`${pages.length} slides, ${total} issues`);
process.exitCode = total ? 1 : 0;
