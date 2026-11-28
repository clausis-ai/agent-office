// Copies the repo LICENSE, NOTICE and THIRD_PARTY_NOTICES into the package being packed (npm and
// pnpm run `prepack` in the package directory), so every tarball carries them.
import { copyFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL("..", import.meta.url));
for (const file of ["LICENSE", "NOTICE", "THIRD_PARTY_NOTICES"]) copyFileSync(`${root}${file}`, `${process.cwd()}/${file}`);
