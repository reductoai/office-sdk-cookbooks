import assert from "node:assert/strict";
import { test } from "node:test";
import { columnScene } from "../src/core/components/column/scene.ts";
import { DEFAULT_STACKED_COLUMN } from "../src/core/components/column-state.ts";
import { texts } from "../src/core/chart/scene.ts";

// A line point at zero puts its marker on the baseline, over the category labels' row.
test("a line marker on the baseline does not crowd out a category label", () => {
  const scene = columnScene({
    ...DEFAULT_STACKED_COLUMN,
    widthPt: 400,
    heightPt: 160,
    fontSize: 8,
    series: [
      { name: "Revenue", color: "#A61C1C" },
      { name: "Margin", color: "#1F2937", type: "line", marker: "circle" },
    ],
    columns: [5, 9, 7, 12].map((v, i) => ({ label: String(2021 + i), values: [v, i === 3 ? 0 : v / 2] })),
  });
  const cats = texts(scene).filter((t) => t.role === "category").map((t) => t.lines.join(" "));
  assert.deepEqual(cats, ["2021", "2022", "2023", "2024"]);
});
