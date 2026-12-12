import { writeFileSync } from "node:fs";
import { compile, renderSvg } from "@reductoai/charts";
import * as charts from "./charts.ts";

for (const [name, spec] of Object.entries(charts)) {
  const scene = compile(spec, { width: 580, height: 320 });
  writeFileSync(name + ".svg", renderSvg(scene));
  if (scene.dropped.length) console.warn(name, scene.dropped);
}
