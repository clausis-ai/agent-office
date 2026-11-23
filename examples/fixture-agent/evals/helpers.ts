// Matchers for the office tool results the fixture script produces.

interface Created {
  ok: boolean;
  file?: { path: string; filename: string; mediaType: string; size: number };
  findings?: unknown[];
}

interface Read {
  ok: boolean;
  kind?: string;
  text?: string;
}

/** A create result that wrote a non-empty file of `kind` under office/ in the sandbox. */
export function createdFile(kind: "xlsx" | "pptx" | "docx" | "csv") {
  return (value: unknown) => {
    const out = value as Created;
    return out.ok === true && !!out.file && out.file.size > 0 && out.file.path.endsWith(`.${kind}`) && out.file.path.includes("/office/");
  };
}

/** A read_text result of `kind` whose text includes every snippet. */
export function readBack(kind: string, ...snippets: string[]) {
  return (value: unknown) => {
    const out = value as Read;
    return out.ok === true && out.kind === kind && snippets.every((s) => out.text?.includes(s));
  };
}
