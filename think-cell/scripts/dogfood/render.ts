import "../harness/license.ts";
import { mkdirSync, writeFileSync } from "node:fs";
import { PowerPointPresentation } from "@reductoai/pptx/node";

/** Writes the deck and one PNG per slide under out/dogfood/<name>. */
export async function renderDeck(name: string, bytes: Uint8Array): Promise<void> {
  const out = `out/dogfood/${name}`;
  mkdirSync(out, { recursive: true });
  writeFileSync(`${out}/${name}.pptx`, bytes);
  const deck = await PowerPointPresentation.fromBytes(bytes);
  const pages = process.argv[2] ? process.argv[2].split(",").map((n) => Number(n) - 1) : undefined;
  for (const p of await deck.toPng({ scale: 1.5, pages, includeHiddenSlides: true }))
    writeFileSync(`${out}/slide-${String(p.page + 1).padStart(2, "0")}.png`, p.png);
  console.log("ok", out);
}
