import { sameBytes } from "./package";
import { entryData, readEntries } from "./zip";

export interface PackageComparison {
  /** Parts whose stored record (header and compressed bytes) is identical. */
  identical: string[];
  /** Parts whose content differs. */
  changed: string[];
  added: string[];
  removed: string[];
  /** Parts with the same content but a different stored record (recompressed). */
  recompressed: string[];
}

/** Compares two packages part by part, for checking that an edit left the rest alone. */
export function comparePackages(before: Uint8Array, after: Uint8Array): PackageComparison {
  const a = new Map(readEntries(before).map((e) => [e.name, e]));
  const b = new Map(readEntries(after).map((e) => [e.name, e]));
  const out: PackageComparison = { identical: [], changed: [], added: [], removed: [], recompressed: [] };
  for (const [name, ea] of a) {
    const eb = b.get(name);
    if (!eb) out.removed.push(name);
    else if (sameBytes(ea.local, eb.local)) out.identical.push(name);
    else if (sameBytes(entryData(ea), entryData(eb))) out.recompressed.push(name);
    else out.changed.push(name);
  }
  for (const name of b.keys()) if (!a.has(name)) out.added.push(name);
  return out;
}
