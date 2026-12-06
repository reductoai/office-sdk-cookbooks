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

// zod: the chart state schemas, the one source of the state types and of validation.
const PACKAGES = ["@reductoai/pptx/components", "@reductoai/pptx/officejs", "zod"];

test("src/core imports only itself, zod and the headless pptx entries", () => {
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

/** The agent surface: everything an agent scripts with; the editor and the studio sit on top of it. */
const AGENT = ["core", "sheet", "excel"].map((d) => join(root, "src", d));
const AGENT_PACKAGES = [...PACKAGES, "@reductoai/xlsx", "@reductoai/xlsx/officejs"];

test("the agent surface never imports the editor or the studio", () => {
  const bad: string[] = [];
  for (const file of AGENT.flatMap(files)) {
    const text = readFileSync(file, "utf8");
    for (const [, spec] of text.matchAll(/from "([^"]+)"/g)) {
      const local =
        spec!.startsWith(".") && AGENT.some((d) => resolve(dirname(file), spec!).startsWith(d));
      if (!local && !AGENT_PACKAGES.includes(spec!)) bad.push(`${relative(root, file)}: ${spec}`);
    }
  }
  assert.deepEqual(bad, []);
});

test("the agent surface touches no DOM", () => {
  const bad = AGENT.flatMap(files).filter((f) =>
    /\b(document|window|HTMLElement)\b/.test(readFileSync(f, "utf8")),
  );
  assert.deepEqual(
    bad.map((f) => relative(root, f)),
    [],
  );
});
