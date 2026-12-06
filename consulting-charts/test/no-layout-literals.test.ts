// Chart code holds no layout numbers: sizes, gaps and costs are theme tokens (src/core/chart/theme.ts).
// Default states (DEFAULT_* objects) and the state/format files are data and are not checked.
import assert from "node:assert/strict";
import { readdirSync, readFileSync } from "node:fs";
import test from "node:test";

// Every chart file; shared.ts (palettes, number formats) and column-state.ts (state types) are data.
const DATA = new Set(["shared.ts", "column-state.ts"]);
const PORTED = ["src/core/components", "src/core/components/column"].flatMap((dir) =>
  readdirSync(dir)
    .filter((f) => f.endsWith(".ts") && !DATA.has(f))
    .map((f) => `${dir}/${f}`),
);

/** Arithmetic, not layout: halves, doubles, the log base, percent. */
const ALLOWED = new Set([0, 0.5, 1, 2, 10, 100]);

function literals(src: string): string[] {
  const code = src
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .replace(/\/\/.*$/gm, "")
    .replace(/(["'`])(?:\\.|(?!\1)[^\\\n])*\1/g, '""')
    .replace(/^export const DEFAULT_\w+[^=]*= \{[\s\S]*?^\};$/gm, (m) => m.replace(/[^\n]/g, ""));
  return code.split("\n").flatMap((line, i) =>
    (line.match(/(?<![\w.])\d+(?:\.\d+)?(?:e-?\d+)?(?!\w)/g) ?? [])
      .filter((n) => !ALLOWED.has(Number(n)))
      .map((n) => `${i + 1}: ${n} in ${line.trim()}`),
  );
}

for (const file of PORTED)
  test(`${file} has no layout literals`, () => {
    assert.deepEqual(literals(readFileSync(new URL(`../${file}`, import.meta.url), "utf8")), []);
  });
