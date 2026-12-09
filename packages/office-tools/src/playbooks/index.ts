// The playbooks, and each one as a Markdown file an Agent Skill ships in its
// references/ folder.

import { EXCEL_PLAYBOOKS } from "./excel";
import { POWERPOINT_PLAYBOOKS } from "./powerpoint";
import type { Playbook, PlaybookSkill } from "./types";
import { WORD_PLAYBOOKS } from "./word";

export type { Playbook, PlaybookEdit, PlaybookExample, PlaybookSkill } from "./types";

/** Every playbook, grouped by skill: Excel, Word, PowerPoint. */
export function officePlaybooks(skill?: PlaybookSkill): Playbook[] {
  const all = [...EXCEL_PLAYBOOKS, ...WORD_PLAYBOOKS, ...POWERPOINT_PLAYBOOKS];
  return skill ? all.filter((p) => p.skill === skill) : all;
}

const EXTENSION: Record<string, string> = { create_workbook: "xlsx", create_document: "docx", create_deck: "pptx" };

/** JSON with short objects and arrays kept on one line, so a long spec stays readable. */
export function compactJson(value: unknown, width = 100): string {
  const write = (v: unknown, indent: string): string => {
    const flat = JSON.stringify(v);
    if (flat === undefined) return "null";
    if (v === null || typeof v !== "object" || indent.length + flat.length <= width) return flat;
    const inner = `${indent}  `;
    if (Array.isArray(v)) return `[\n${v.map((x) => inner + write(x, inner)).join(",\n")}\n${indent}]`;
    const entries = Object.entries(v as Record<string, unknown>).filter(([, x]) => x !== undefined);
    return `{\n${entries.map(([k, x]) => `${inner}${JSON.stringify(k)}: ${write(x, inner)}`).join(",\n")}\n${indent}}`;
  };
  return write(value, "");
}

/** The file of the example a playbook's edit runs on. */
export function editTarget(playbook: Playbook, all: Playbook[] = officePlaybooks()): string | undefined {
  const base = playbook.edit?.on ? all.find((p) => p.name === playbook.edit?.on) : playbook;
  return base?.example ? `${base.example.filename}.${EXTENSION[base.example.tool]}` : undefined;
}

/** The playbook as references/<name>.md. */
export function playbookMarkdown(playbook: Playbook, all: Playbook[] = officePlaybooks()): string {
  const parts = [`# ${playbook.title}`, "", `Use this when: ${playbook.when}`, "", trimNewlines(playbook.body)];
  const { example, edit } = playbook;
  if (example) {
    parts.push(
      "",
      "## Example",
      "",
      `A complete \`${example.tool}\` call that builds with no findings. Use its structure, not its content: every figure, name and date in your file comes from the person.`,
      "",
      "```json",
      compactJson({ filename: example.filename, spec: example.spec }),
      "```",
    );
  }
  if (edit) {
    const target = editTarget(playbook, all) ?? `file.${edit.tool === "edit_workbook" ? "xlsx" : edit.tool === "edit_document" ? "docx" : "pptx"}`;
    parts.push("", "## Example edit", "", `${edit.note} The \`${edit.tool}\` call:`, "", "```json", compactJson({ path: target, plan: edit.plan }), "```");
  }
  return `${parts.join("\n")}\n`;
}

/** The text without its trailing newlines. */
function trimNewlines(text: string): string {
  let end = text.length;
  while (end > 0 && text[end - 1] === "\n") end--;
  return text.slice(0, end);
}
