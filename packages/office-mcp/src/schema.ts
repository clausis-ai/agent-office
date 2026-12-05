// The tool schemas come from @vatsonai/office-tools as zod 4 objects. The v2
// MCP SDK takes any Standard Schema that can also give its JSON Schema
// (`StandardSchemaWithJSON`). This adapter wraps a zod schema in that shape:
// zod checks the arguments, and z.toJSONSchema writes the JSON Schema once per
// direction (input for tools/list, output for structured results). Every
// object says `additionalProperties: false`, as tools/list did before zod 4,
// so a model sees the same closed shapes.

import type { StandardSchemaWithJSON } from "@modelcontextprotocol/server";
import { z } from "zod";

/** Objects without an explicit rule for extra keys get `additionalProperties: false`. */
function closeObjects(ctx: { jsonSchema: Record<string, unknown> }): void {
  const json = ctx.jsonSchema;
  if (json.type === "object" && json.additionalProperties === undefined) json.additionalProperties = false;
}

/** A zod schema as a Standard Schema with JSON Schema, for `registerTool`. */
export function standardSchema<T extends z.ZodType>(schema: T): StandardSchemaWithJSON<z.input<T>, z.output<T>> {
  const cache: Partial<Record<"input" | "output", Record<string, unknown>>> = {};
  // Converted once, then copied, so the SDK can never change the cached schema.
  const json = (io: "input" | "output") => () =>
    structuredClone((cache[io] ??= z.toJSONSchema(schema, { io, target: "draft-07", unrepresentable: "any", override: closeObjects }) as Record<string, unknown>));
  return {
    "~standard": {
      version: 1,
      vendor: "zod",
      validate: (value) => schema["~standard"].validate(value) as ReturnType<StandardSchemaWithJSON<z.input<T>, z.output<T>>["~standard"]["validate"]>,
      jsonSchema: { input: json("input"), output: json("output") },
    },
  };
}
