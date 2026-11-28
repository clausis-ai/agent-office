// The tool schemas come from @vatsonai/office-tools as zod 3 objects. The v2
// MCP SDK takes any Standard Schema that can also give its JSON Schema
// (`StandardSchemaWithJSON`). This adapter wraps a zod 3 schema in that shape:
// zod 3 still checks the arguments, and zod-to-json-schema writes the JSON
// Schema with the settings the v1 SDK used, so tools/list stays the same.

import type { StandardSchemaWithJSON } from "@modelcontextprotocol/server";
import type { z } from "zod";
import { zodToJsonSchema } from "zod-to-json-schema";

/** A zod 3 schema as a Standard Schema with JSON Schema, for `registerTool`. */
export function standardSchema<T extends z.ZodTypeAny>(schema: T): StandardSchemaWithJSON<z.input<T>, z.output<T>> {
  const cache: Partial<Record<"input" | "output", Record<string, unknown>>> = {};
  // Converted once, then copied, so the SDK can never change the cached schema.
  const json = (io: "input" | "output") => () => structuredClone((cache[io] ??= zodToJsonSchema(schema, { strictUnions: true, pipeStrategy: io }) as Record<string, unknown>));
  return {
    "~standard": {
      version: 1,
      vendor: "zod",
      validate: (value) => schema["~standard"].validate(value),
      jsonSchema: { input: json("input"), output: json("output") },
    },
  };
}
