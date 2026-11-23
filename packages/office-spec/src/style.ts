// Writing-style checks (rules S1..S4) are not part of this release; they are
// planned for v0.2. This file keeps the types the look-and-fix loops accept,
// so a caller can already pass a style target. Until then `checkStyle` finds
// nothing and the loops behave exactly as with no style.

/** What the deterministic style checks compare the text against. Every field is optional. */
export interface StyleTarget {
  bannedTerms?: readonly string[];
  /** Characters the style excludes, with the replacement it asks for. */
  excludedCharacters?: readonly { char: string; replacement?: string }[];
  /** Words per sentence above which a sentence is flagged. Unset = not checked. */
  maxSentenceWords?: number;
}

export interface StyleIssue {
  rule: "S1" | "S2" | "S3" | "S4";
  /** The spec path (or document location) of the text. */
  path: string;
  message: string;
}

/** A text the reader sees, keyed by where it lives. */
export type StyleText = readonly [path: string, text: string];

/** Style findings over the visible texts. v0.1: always empty (see the file header). */
export function checkStyle(_texts: readonly StyleText[], _target: StyleTarget, _max?: number): StyleIssue[] {
  return [];
}
