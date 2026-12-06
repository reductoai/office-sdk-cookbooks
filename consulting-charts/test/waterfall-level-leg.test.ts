import assert from "node:assert/strict";
import { test } from "node:test";
import { flatten, texts } from "../src/core/chart/scene.ts";
import { DEFAULT_WATERFALL, waterfallScene } from "../src/core/components/waterfall.ts";

test("a total label under a level arrow's leg stays clear of the leg", () => {
  const scene = waterfallScene({
    ...DEFAULT_WATERFALL,
    series: DEFAULT_WATERFALL.series.slice(0, 1),
    columns: [
      { label: "A", kind: "step", values: [100] },
      { label: "Rev", kind: "total" },
      { label: "Cost", kind: "step", values: [-6] },
      { label: "GM", kind: "total" },
      { label: "X", kind: "step", values: [-3] },
      { label: "EBIT", kind: "total" },
    ],
    arrows: [{ from: "Rev", to: "EBIT", mode: "delta" }],
  });
  const leg = flatten(scene.marks).find((m) => m.role === "arrow-leg");
  assert.ok(leg?.kind === "line");
  const y = leg.seg[0].y;
  const gm = texts(scene).find((t) => t.lines.join(" ") === "94")!;
  assert.ok(gm.box.top >= y || gm.box.top + gm.box.height <= y, "the leg does not cross the label");
});
