import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";

import { Markdown } from "fumadocs-core/content/md";

/**
 * The release notes, read from the CHANGELOG.md of every package when the
 * site is built. The packages are linked and share a version, so each
 * release shows once, with the notes of every package that changed.
 */
function releases() {
  const root = join(process.cwd(), "../../packages");
  const byVersion = new Map<string, { pkg: string; body: string }[]>();
  for (const dir of readdirSync(root).sort()) {
    let text: string;
    try {
      text = readFileSync(join(root, dir, "CHANGELOG.md"), "utf8");
    } catch {
      continue;
    }
    const pkg = text.match(/^# (.+)$/m)?.[1]?.trim() ?? dir;
    for (const part of text.split(/^## /m).slice(1)) {
      const version = part.split("\n", 1)[0].trim();
      const body = part
        .slice(version.length)
        // "Updated dependencies" lists say nothing a reader needs here.
        .replace(/^- Updated dependencies(?:\s*\[[^\]]*\])?\n(?:\s+- .*\n?)*/gm, "")
        .replace(/^### (Major|Minor|Patch) Changes\s*(?=^### |$(?![\s\S]))/gm, "")
        .trim();
      if (!body) continue;
      const list = byVersion.get(version) ?? [];
      list.push({ pkg, body });
      byVersion.set(version, list);
    }
  }
  const order = (v: string) => v.split(".").map((n) => Number.parseInt(n, 10) || 0);
  return [...byVersion.entries()].sort(([a], [b]) => {
    const x = order(a);
    const y = order(b);
    for (let i = 0; i < 3; i++) if (x[i] !== y[i]) return y[i] - x[i];
    return 0;
  });
}

export async function Changelog() {
  const list = releases();
  return (
    <div className="vo-changelog">
      {await Promise.all(
        list.map(async ([version, notes]) => {
          // The first release repeats one note in every package: show it once.
          const seen = new Set<string>();
          const unique = notes.filter((n) => (seen.has(n.body) ? false : (seen.add(n.body), true)));
          return (
            <section key={version} className="vo-release">
              <h2 id={`v${version.replace(/\./g, "-")}`}>{version}</h2>
              {unique.map((n) => (
                  <div key={n.pkg} className="vo-release-pkg">
                    {unique.length > 1 ? <h3>{n.pkg}</h3> : null}
                    <Markdown>{n.body.replace(/^### /gm, "#### ")}</Markdown>
                  </div>
                ))}
            </section>
          );
        }),
      )}
    </div>
  );
}
