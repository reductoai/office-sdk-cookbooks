import { readFile, writeFile, mkdir, copyFile } from "node:fs/promises";
import { rollup } from "rollup";
import { dts } from "rollup-plugin-dts";

const { dependencies } = JSON.parse(await readFile("package.json", "utf8"));
const runtime = { zod: dependencies.zod };
const examples = ["charts.ts", "officejs.ts", "svg.ts", "theme.ts"];
const out = "out/lib";
await mkdir(out, { recursive: true });
const entries = { ".": "library", "./pptx": "index", "./kernel": "chart/index", "./svg": "svg" };
const exports = {};
for (const [key, input] of Object.entries(entries)) {
  const name = key === "." ? "charts" : key.slice(2);
  exports[key] = { types: `./${name}.d.ts`, import: `./${name}.js` };
  for (const ext of ["js", "d.ts"]) {
    const bundle = await rollup({
      input: `out/modules/${input}.${ext}`,
      external: (id) => Object.hasOwn(runtime, id) || id.startsWith("@reductoai/"),
      treeshake: { moduleSideEffects: false },
      plugins: ext === "js" ? [] : [dts()],
      onwarn(warning, warn) {
        if (warning.code === "UNRESOLVED_IMPORT") throw new Error(warning.message);
        if (warning.code !== "UNUSED_EXTERNAL_IMPORT") warn(warning);
      },
    });
    const { output } = await bundle.write({ format: "es", file: `${out}/${name}.${ext}` });
    await bundle.close();
    if (key !== "./pptx" && output.some((chunk) => chunk.imports?.some((id) => id.startsWith("@reductoai/"))))
      throw new Error(`Unexpected Office dependency in ${name}.${ext}`);
  }
}
await writeFile(
  `${out}/package.json`,
  JSON.stringify(
    {
      name: "@reductoai/charts",
      version: "0.1.0-alpha.3",
      type: "module",
      exports,
      files: [
        ...Object.values(exports).flatMap((entry) => Object.values(entry).map((file) => file.slice(2))),
        ...examples,
      ],
      dependencies: runtime,
      peerDependencies: { "@reductoai/pptx": dependencies["@reductoai/pptx"] },
      peerDependenciesMeta: { "@reductoai/pptx": { optional: true } },
    },
    null,
    2,
  ) + "\n",
);
await copyFile("docs/library.md", `${out}/README.md`);
for (const file of examples) await copyFile(`examples/${file}`, `${out}/${file}`);
