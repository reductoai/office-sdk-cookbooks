// The agent skill in skills/consulting-charts is generated from src/core: it must be current, and its examples must run.
import "./support/license.ts";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import test from "node:test";
import { PowerPointPresentation } from "@reductoai/pptx/officejs";
import { BUNDLE, SKILL, banner, references } from "../skills/build.ts";
import { readCharts } from "../src/core/index.ts";

const STALE = "is behind src/core: run `pnpm build:skill`";

test("the skill's bundle and references are built from the current source", async () => {
  assert.equal(readFileSync(BUNDLE, "utf8").split("\n", 1)[0], banner(), `the bundle ${STALE}`);
  for (const [path, text] of await references())
    assert.equal(readFileSync(join(SKILL, path), "utf8"), text, `${path} ${STALE}`);
});

test("the examples in SKILL.md run against the bundle as written", async () => {
  const examples = [...readFileSync(join(SKILL, "SKILL.md"), "utf8").matchAll(/```js\n([\s\S]*?)```/g)];
  assert.ok(examples.length >= 3, "SKILL.md has its examples");
  // Each runs from beside the bundle, where an agent is told to put its script, and writes into a scratch folder.
  const out = mkdtempSync(join(tmpdir(), "skill-"));
  const scripts = examples.map((_, i) => join(dirname(BUNDLE), `.example-${i}.mjs`));
  try {
    examples.forEach(([, code], i) => {
      writeFileSync(scripts[i]!, code!);
      execFileSync(process.execPath, [scripts[i]!], { cwd: out, stdio: "pipe" });
    });
    for (const file of ["bridge.pptx", "bridge.png", "market.pptx"])
      assert.ok(existsSync(join(out, file)), `an example wrote ${file}`);
    const market = await PowerPointPresentation.fromBytes(readFileSync(join(out, "market.pptx")));
    const pie = readCharts(market).find((c) => c.kind === "pie");
    assert.deepEqual(
      pie?.state.slices.map((s: { value: number }) => s.value),
      [70, 30],
      "the last example changed the pie the second one drew",
    );
    assert.equal(readCharts(market).length, 2, "both charts of the slide are still charts");
  } finally {
    for (const script of scripts) rmSync(script, { force: true });
    rmSync(out, { recursive: true, force: true });
  }
});
