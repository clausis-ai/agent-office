import { fileURLToPath } from "node:url";

/** Test against the sibling packages' sources, so tests never need a build first. */
export const workspaceAlias = Object.fromEntries(
  ["office-spec", "office-compile", "office-render", "office-read", "office-style", "office-edit", "office-tools"].map((name) => [
    `@vatsonai/${name}`,
    fileURLToPath(new URL(`./packages/${name}/src/index.ts`, import.meta.url)),
  ]),
);
