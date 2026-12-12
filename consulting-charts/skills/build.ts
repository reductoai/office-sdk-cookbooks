/**
 * Builds the `consulting-charts` agent skill from `src/core`: `node skills/build.ts` (`pnpm build:skill`).
 *
 * - `scripts/consulting-charts.js`: the headless API as one file, needing only `@reductoai/pptx`
 * - `references/<kind>.md`: each chart kind's catalog entry, its schemas as written in the source, and a sample
 * - `references/actions.md`: `docs/agent-actions.md` without the rows that need `src/excel`
 * - the chart table in `SKILL.md`
 *
 * `test/skill.test.ts` fails when any of these is behind the source.
 */
import { createHash } from "node:crypto";
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join, relative } from "node:path";
import { fileURLToPath } from "node:url";
import ts from "typescript";

const ROOT = fileURLToPath(new URL("..", import.meta.url));
const CORE = join(ROOT, "src/core");
export const SKILL = join(ROOT, "skills/consulting-charts");
export const BUNDLE = join(SKILL, "scripts/consulting-charts.js");
const read = (path: string) => readFileSync(path, "utf8");

const coreFiles = () =>
  readdirSync(CORE, { recursive: true, encoding: "utf8" })
    .filter((f) => f.endsWith(".ts"))
    .sort()
    .map((f) => join(CORE, f));

/** What the bundle was built from: its first line carries this, so a stale bundle shows. */
export function coreHash(): string {
  const hash = createHash("sha256");
  for (const file of coreFiles()) hash.update(relative(CORE, file)).update(read(file));
  return hash.digest("hex").slice(0, 16);
}
export const banner = () => `// consulting-charts, built from src/core ${coreHash()}. Do not edit.`;

type Schema = { name: string; text: string; order: number };

/** Every schema of the core, with its comment, in source order. */
function schemas(): Map<string, Schema> {
  const found = new Map<string, Schema>();
  for (const file of coreFiles()) {
    const source = ts.createSourceFile(file, read(file), ts.ScriptTarget.Latest, true);
    for (const statement of source.statements) {
      if (!ts.isVariableStatement(statement)) continue;
      const [decl] = statement.declarationList.declarations;
      // A schema is built with `z.`, or from another schema and then has a type of its own name inferred from it.
      const name = decl?.name.getText();
      const typed = source.text.includes(`type ${name} = z.infer<typeof ${name}>`);
      if (!name || !(typed || decl?.initializer?.getText().startsWith("z."))) continue;
      const text = statement.getFullText().trim().replace(/^export /m, "");
      found.set(name, { name, text, order: found.size });
    }
  }
  return found;
}

/** `name` and the schemas it is built from, those first. */
function withParts(name: string, all: Map<string, Schema>, seen = new Set<string>()): Schema[] {
  const schema = all.get(name);
  if (!schema || seen.has(name)) return [];
  seen.add(name);
  const parts = [...schema.text.matchAll(/\b[A-Z]\w*\b/g)].flatMap(([word]) =>
    withParts(word, all, seen),
  );
  return [...parts, schema];
}

type JsonSchema = { properties: Record<string, JsonSchema>; required?: string[]; const?: string };

/** The generated files of the skill, by path under it. */
export async function references(): Promise<Map<string, string>> {
  const core = await import("../src/core/index.ts");
  const all = schemas();
  const specText = read(join(CORE, "spec.ts"));
  const forms = (core.chartSpecJsonSchema() as { oneOf: JsonSchema[] }).oneOf;
  const samples = Object.entries(core).filter(([name]) => name.startsWith("DEFAULT_"));
  const out = new Map<string, string>();

  // One reference per kind: the kind's entry, then each slide pattern of it (an entry naming a sample) with its sample.
  for (const entry of core.CHART_CATALOG.filter((e) => !e.sample)) {
    const kind = entry.kind;
    const patterns = core.CHART_CATALOG.filter((e) => e.kind === kind && e.sample);
    const patternSamples = new Set(patterns.map((e) => e.sample));
    const state = new RegExp(`spec\\("${kind}",\\s*(?:filled\\()?(\\w+)`).exec(specText)?.[1];
    if (!state) throw new Error(`no state schema for ${kind} in spec.ts`);
    const form = forms.find((f) => f.properties.kind!.const === kind)!;
    const required = form.properties.state!.required ?? [];
    // The kind's own sample first: DEFAULT_PROCESS_FLOW for processFlow.
    const own = `DEFAULT_${kind.replace(/[A-Z]/g, "_$&").toUpperCase()}`;
    const mine = samples
      .filter(([, sample]) => core.validateChartSpec({ kind, state: sample } as never).ok)
      .sort(([a], [b]) => Number(b === own) - Number(a === own));
    const parts = [...withParts(state, all), ...withParts("ChartCommon", all)];
    const unique = [...new Set(parts)].sort((a, b) => a.order - b.order);
    const [first, ...others] = mine.filter(([n]) => !patternSamples.has(n));
    const sampleOf = (name: string) => {
      const state = (core as Record<string, unknown>)[name];
      if (!state || !core.validateChartSpec({ kind, state } as never).ok) throw new Error(`no valid sample ${name}`);
      return "```json\n" + JSON.stringify({ kind, state }) + "\n```";
    };
    out.set(
      `references/${kind}.md`,
      [
        `# ${kind}: ${entry.name}`,
        `Best for: ${entry.bestFor}`,
        `What it can show:\n\n${entry.keyAnnotations.map((a) => `- ${a}`).join("\n")}`,
        "## Fields",
        `The spec is \`{ kind: "${kind}", state }\`. \`state\` takes the fields of \`${state}\` and of \`ChartCommon\`. ` +
          `${required.map((r) => `\`${r}\``).join(" and ")} must be given; every other field is optional in a spec, ` +
          "whatever the schema below says, and falls back to the default look. " +
          "These are the schemas the spec is checked against:",
        "```ts\n" + unique.map((s) => s.text).join("\n\n") + "\n```",
        ...(first
          ? [
              "## Sample",
              `The bundle exports this sample's state as \`${first[0]}\`. As a spec:`,
              "```json\n" + JSON.stringify({ kind, state: first[1] }) + "\n```",
              others.length
                ? `More sample states of this kind, also exported: ${others.map(([n]) => `\`${n}\``).join(", ")}.`
                : "",
            ]
          : []),
        ...patterns.flatMap((p) => [
          `## Pattern: ${p.name}`,
          `Best for: ${p.bestFor}`,
          `What it shows:\n\n${p.keyAnnotations.map((a) => `- ${a}`).join("\n")}`,
          `The bundle exports this pattern's state as \`${p.sample}\`. As a spec:`,
          sampleOf(p.sample!),
        ]),
      ]
        .filter(Boolean)
        .join("\n\n") + "\n",
    );
  }

  // The action table, without the rows whose code needs the Excel modules the bundle leaves out.
  const excel = Object.keys(await import("../src/excel/index.ts")).filter((n) => !(n in core));
  const needsExcel = new RegExp(`\\b(${excel.join("|")})\\b|src/excel`);
  out.set(
    "references/actions.md",
    read(join(ROOT, "docs/agent-actions.md"))
      .split("\n")
      .filter((line) => !(line.startsWith("|") && needsExcel.test(line)))
      .join("\n")
      .replace(/`test\/[^\n]*\n[^\n]*exercise them\.\n/, ""),
  );

  const rows = core.CHART_CATALOG.map(
    (e) =>
      `| \`${e.kind}\` | ${e.name}${e.sample ? ` (sample \`${e.sample}\`)` : ""} | ${e.bestFor} | [${e.kind}.md](references/${e.kind}.md) |`,
  );
  const table = ["| Kind | Chart | Best for | Fields |", "| --- | --- | --- | --- |", ...rows];
  out.set(
    "SKILL.md",
    read(join(SKILL, "SKILL.md")).replace(
      /(<!-- charts -->\n)[\s\S]*?(<!-- \/charts -->)/,
      (_, open, close) => `${open}${table.join("\n")}\n${close}`,
    ),
  );
  return out;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const { build } = await import("vite");
  await build({
    configFile: false,
    root: ROOT,
    logLevel: "warn",
    build: {
      lib: { entry: "src/core/index.ts", formats: ["es"], fileName: () => "consulting-charts.js" },
      outDir: join(SKILL, "scripts"),
      emptyOutDir: false,
      minify: false,
      license: { fileName: "THIRD-PARTY.md" },
      rollupOptions: { external: [/^@reductoai\//], output: { banner: banner() } },
    },
  });
  for (const [path, text] of await references()) writeFileSync(join(SKILL, path), text);
}
