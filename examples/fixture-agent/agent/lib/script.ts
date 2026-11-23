import { EXAMPLE_DECK_SPEC, EXAMPLE_DOCUMENT_SPEC, EXAMPLE_WORKBOOK_SPEC } from "@vatsonai/office-spec";

// A scripted model for the offline mount test. A user message names a step
// ("fixture: workbook", ...); the script calls the matching office tool, then
// reads the file it made back with read_text, then replies with what it saw.
// No model provider is called.

interface Request {
  lastUserMessage: string | null;
  toolResults: readonly { name: string; output: unknown; isError: boolean }[];
}

type Response = string | { text?: string; toolCalls?: { name: string; input?: unknown }[] };

const CREATE: Record<string, { name: string; input: unknown }> = {
  workbook: { name: "office__create_workbook", input: { filename: "fixture plan", spec: EXAMPLE_WORKBOOK_SPEC } },
  deck: { name: "office__create_deck", input: { filename: "fixture deck", spec: EXAMPLE_DECK_SPEC } },
  document: { name: "office__create_document", input: { filename: "fixture document", spec: EXAMPLE_DOCUMENT_SPEC } },
  csv: {
    name: "office__write_csv",
    input: { filename: "fixture rows", header: ["Item", "Amount"], rows: [["Rent", 1200], ["=HYPERLINK(\"x\")", 5]] },
  },
};

/** The sandbox path in a create result's model text: "Created x (..) at /path." */
function createdPath(output: unknown): string | null {
  const text = typeof output === "string" ? output : JSON.stringify(output);
  return /\bat (\/\S+?)\.\n/.exec(text)?.[1] ?? null;
}

export function respond({ lastUserMessage, toolResults }: Request): Response {
  const message = lastUserMessage ?? "";
  const step = /fixture: (workbook|deck|document|csv|attachment|preview)/.exec(message)?.[1];

  if (step === "attachment") {
    const path = /Attached file (\/\S+)/.exec(message)?.[1];
    if (!path) return `No attachment label found in: ${message}`;
    if (toolResults.length === 0) return { toolCalls: [{ name: "office__read_text", input: { path } }] };
    return `RESULT ${JSON.stringify(toolResults.at(-1)?.output)}`;
  }

  if (step === "preview") {
    // Create a deck, preview it, reply with the preview result.
    if (toolResults.length === 0) return { toolCalls: [CREATE.deck!] };
    if (toolResults.length === 1) {
      const path = createdPath(toolResults[0]!.output);
      if (!path) return `NO PATH ${JSON.stringify(toolResults[0]!.output)}`;
      return { toolCalls: [{ name: "office__preview_file", input: { path, images: true, pages: "1-2" } }] };
    }
    return `RESULT ${JSON.stringify(toolResults.at(-1)?.output)}`;
  }

  const create = step ? CREATE[step] : undefined;
  if (!create) return "Say 'fixture: workbook', 'deck', 'document', 'csv', 'attachment' or 'preview'.";
  if (toolResults.length === 0) return { toolCalls: [create] };
  const made = toolResults[0]!;
  if (made.isError) return `FAILED ${JSON.stringify(made.output)}`;
  if (toolResults.length === 1) {
    const path = createdPath(made.output);
    if (!path) return `NO PATH ${JSON.stringify(made.output)}`;
    return { toolCalls: [{ name: "office__read_text", input: { path } }] };
  }
  return `RESULT ${JSON.stringify(toolResults.at(-1)?.output)}`;
}
