import { fileURLToPath } from "node:url";
import { defineConfig } from "vitest/config";
import { workspaceAlias } from "../../vitest.shared";

// The same tests run twice: against ai 7 (the dev dependency) and against
// ai 6 (installed as `ai-v6`), the two majors the peer range allows.
const v6 = (path: string) => fileURLToPath(new URL(`./node_modules/ai-v6/${path}`, import.meta.url));

export default defineConfig({
  test: {
    globals: true,
    testTimeout: 60_000,
    projects: [
      { resolve: { alias: workspaceAlias }, test: { name: "ai7", include: ["__tests__/**/*.test.ts"] } },
      {
        resolve: { alias: [{ find: /^ai\/test$/, replacement: v6("dist/test/index.mjs") }, { find: /^ai$/, replacement: v6("dist/index.mjs") }, ...Object.entries(workspaceAlias).map(([find, replacement]) => ({ find, replacement }))] },
        test: { name: "ai6", include: ["__tests__/**/*.test.ts"] },
      },
    ],
  },
});
