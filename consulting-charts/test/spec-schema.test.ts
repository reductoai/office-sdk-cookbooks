import assert from "node:assert/strict";
import { test } from "node:test";
import { chartSpecJsonSchema } from "../src/core/index.ts";
import { SPEC_KINDS } from "../src/core/spec.ts";

type Node = { type?: string; const?: unknown; properties?: Record<string, Node> } & Record<
  string,
  unknown
>;

test("the JSON Schema of a chart spec has one closed form per kind", () => {
  const schema = chartSpecJsonSchema() as { $schema?: string; oneOf?: Node[] };
  assert.match(schema.$schema ?? "", /json-schema\.org/);
  const forms = schema.oneOf ?? [];
  assert.deepEqual(
    forms.map((f) => f.properties?.kind?.const),
    [...SPEC_KINDS],
  );
  for (const form of forms) {
    const state = form.properties!.state!;
    assert.equal(form.additionalProperties, false);
    assert.equal(state.type, "object");
    assert.equal(
      state.additionalProperties,
      false,
      `${String(form.properties!.kind!.const)} state is closed`,
    );
    assert.ok(Object.keys(state.properties ?? {}).length > 1);
  }
  const column = forms.find((f) => f.properties?.kind?.const === "stackedColumn")!.properties!
    .state!;
  assert.deepEqual(column.required, ["series", "columns"]);
  assert.equal((column.properties!.columns as { minItems?: number }).minItems, 1);
});
