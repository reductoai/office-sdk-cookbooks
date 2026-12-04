import "./harness/license.ts";
import { mkdirSync, writeFileSync } from "node:fs";
import { PowerPointPresentation } from "@reductoai/pptx/node";
import { buildStarterDeck } from "../src/app/starter-deck.ts";

const out = process.argv[2] ?? "out/starter";
mkdirSync(out, { recursive: true });
const bytes = await buildStarterDeck();
writeFileSync(`${out}/starter.pptx`, bytes);
const deck = await PowerPointPresentation.fromBytes(bytes);
const pages = process.argv[3] ? process.argv[3].split(",").map(Number) : undefined;
for (const p of await deck.toPng({ scale: 1.5, pages, includeHiddenSlides: true }))
  writeFileSync(`${out}/slide-${String(p.page + 1).padStart(2, "0")}.png`, p.png);
console.log("ok", out);
