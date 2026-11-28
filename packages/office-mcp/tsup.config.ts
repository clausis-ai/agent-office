import { copyFile } from "node:fs/promises";

import { defineConfig } from "tsup";

export default defineConfig({
  entry: ["src/index.ts", "src/cli.ts"],
  format: ["esm"],
  target: "node20",
  platform: "node",
  dts: { entry: "src/index.ts" },
  sourcemap: true,
  clean: true,
  tsconfig: "tsconfig.build.json",
  removeNodeProtocol: false,
  // The MCP Apps view is read at run time from next to the code (src/app.ts).
  onSuccess: () => copyFile("src/preview.html", "dist/preview.html"),
});
