// A playbook is one job done well: what the finished file holds, the steps,
// and the mistakes to check for. Each skill links to its playbooks; an agent
// reads one only when the job matches. The example spec of a playbook is
// built in the tests, so it never drifts from the spec schemas.

import type { DeckEditPlanSchema, DocumentEditPlanSchema, WorkbookEditPlanSchema } from "@vatsonai/office-edit";
import type { z } from "zod";
import type { DeckSpecInput, DocumentSpecInput, WorkbookSpecInput } from "@vatsonai/office-spec";

export type PlaybookSkill = "office-excel" | "office-word" | "office-powerpoint";

export type PlaybookExample =
  | { tool: "create_workbook"; /** Without extension, as the tool takes it. */ filename: string; spec: WorkbookSpecInput }
  | { tool: "create_document"; filename: string; spec: DocumentSpecInput }
  | { tool: "create_deck"; filename: string; spec: DeckSpecInput };

/**
 * An edit plan, shown as the way to change a file. It runs in the tests on
 * the file of the example of playbook `on` (this playbook's own when omitted).
 */
export type PlaybookEdit = { on?: string; note: string } & (
  | { tool: "edit_workbook"; plan: WorkbookEditPlanInput }
  | { tool: "edit_document"; plan: DocumentEditPlanInput }
  | { tool: "edit_deck"; plan: DeckEditPlanInput }
);

type WorkbookEditPlanInput = z.input<typeof WorkbookEditPlanSchema>;
type DocumentEditPlanInput = z.input<typeof DocumentEditPlanSchema>;
type DeckEditPlanInput = z.input<typeof DeckEditPlanSchema>;

export interface Playbook {
  /** File name of the reference, without extension, e.g. `financial-model`. */
  name: string;
  skill: PlaybookSkill;
  title: string;
  /** One line: the requests this playbook is for. */
  when: string;
  /** The playbook text in Markdown, without its title. */
  body: string;
  /** A complete example spec that builds with no findings. */
  example?: PlaybookExample;
  /** A plan that changes the example's file, shown as the way to edit one. */
  edit?: PlaybookEdit;
}
