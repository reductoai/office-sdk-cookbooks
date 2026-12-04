import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { PowerPointPresentation } from "@reductoai/pptx/node";

const [out, ...files] = process.argv.slice(2);
mkdirSync(out, { recursive: true });
for (const f of files) {
  const deck = await PowerPointPresentation.fromBytes(readFileSync(f));
  for (const p of await deck.toPng({ scale: 1.5 }))
    writeFileSync(`${out}/${basename(f, ".pptx")}-${p.page + 1}.png`, p.png);
}
console.log("ok");
