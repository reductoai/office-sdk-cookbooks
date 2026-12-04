import assert from "node:assert/strict";
import { readFileSync, readdirSync } from "node:fs";
import { dirname, join, relative, resolve } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const core = join(root, "src", "core");

function files(dir: string): string[] {
  return readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
    e.isDirectory() ? files(join(dir, e.name)) : e.name.endsWith(".ts") ? [join(dir, e.name)] : [],
  );
}

const PACKAGES = ["@reductoai/pptx/components", "@reductoai/pptx/officejs"];

test("src/core imports only itself and the headless pptx entries", () => {
  const bad: string[] = [];
  for (const file of files(core)) {
    const text = readFileSync(file, "utf8");
    for (const [, spec] of text.matchAll(/from "([^"]+)"/g)) {
      const inCore = spec!.startsWith(".") && resolve(dirname(file), spec!).startsWith(core);
      if (!inCore && !PACKAGES.includes(spec!)) bad.push(`${relative(root, file)}: ${spec}`);
    }
  }
  assert.deepEqual(bad, []);
});

test("src/core touches no DOM", () => {
  const bad = files(core).filter((f) =>
    /\b(document|window|HTMLElement)\b/.test(readFileSync(f, "utf8")),
  );
  assert.deepEqual(
    bad.map((f) => relative(root, f)),
    [],
  );
});
