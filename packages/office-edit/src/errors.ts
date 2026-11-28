// Edit errors name the op and the anchor that was not found, and list the
// nearest candidates so a model can correct the plan in one round.

export class EditError extends Error {
  readonly candidates: string[];
  /** 1-based op number, set by the runner. */
  op?: number;
  constructor(message: string, candidates: readonly string[] = []) {
    super(message);
    this.name = "EditError";
    this.candidates = [...candidates];
  }
}

function norm(s: string): string {
  return s.normalize("NFKC").toLowerCase().replace(/\s+/g, " ").trim();
}

/** Edit distance with an early cap, for ranking candidates. */
function distance(a: string, b: string): number {
  if (a === b) return 0;
  const m = a.length;
  const n = b.length;
  if (Math.abs(m - n) > 40) return Math.abs(m - n);
  let prev = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    const cur = [i];
    for (let j = 1; j <= n; j++) cur[j] = Math.min(prev[j]! + 1, cur[j - 1]! + 1, prev[j - 1]! + (a[i - 1] === b[j - 1] ? 0 : 1));
    prev = cur;
  }
  return prev[n]!;
}

/** Up to `max` candidates closest to `want`: containment first, then edit distance. */
export function nearest(want: string, pool: readonly string[], max = 5): string[] {
  const w = norm(want);
  const seen = new Set<string>();
  const scored = pool
    .filter((p) => p.trim() && !seen.has(p) && seen.add(p))
    .map((p) => {
      const n = norm(p);
      const contains = n.includes(w) || w.includes(n) ? 0 : 1;
      return { p, score: contains * 1000 + distance(w, n.slice(0, w.length + 20)) };
    })
    .sort((a, b) => a.score - b.score);
  return scored.slice(0, max).map((s) => (s.p.length > 80 ? `${s.p.slice(0, 77)}...` : s.p));
}

/** Matching rule for anchors: exact (case-insensitive, spaces folded), else a unique prefix. */
export function matchText(want: string, pool: readonly string[]): number[] {
  const w = norm(want);
  const exact = pool.map((p, i) => (norm(p) === w ? i : -1)).filter((i) => i >= 0);
  if (exact.length) return exact;
  return pool.map((p, i) => (norm(p).startsWith(w) ? i : -1)).filter((i) => i >= 0);
}

export { norm };
