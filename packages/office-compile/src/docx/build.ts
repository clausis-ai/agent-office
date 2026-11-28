import { type PackageReport, validatePackage } from "@vatsonai/office-render";
import { type DocumentSpec, formatIssues, parseDocumentSpec, type SpecIssue } from "@vatsonai/office-spec";
import { applyDocxTemplate, docxTemplateUnsupported } from "../template/docx";
import { compileDocument, type CompileDocumentOptions } from "./compile";

// The document pipeline a tool calls: parse + check the model's spec, compile,
// validate the package. Spec warnings come back as `feedback`.

export interface BuildDocumentOptions extends CompileDocumentOptions {
  /** A .docx (or .dotx) whose styles, numbering, theme, headers, footers and page setup the document inherits. */
  template?: Uint8Array;
}

export interface BuiltDocument {
  ok: true;
  bytes: Uint8Array;
  spec: DocumentSpec;
  warnings: SpecIssue[];
  package: PackageReport;
  ms: { compile: number };
  feedback: string;
  /** Present when a template was applied: what it changed or could not provide. */
  template?: { notes: string[] };
}

export interface DocumentSpecRejected {
  ok: false;
  stage: "spec";
  issues: SpecIssue[];
  feedback: string;
}

export type BuildDocumentResult = BuiltDocument | DocumentSpecRejected;

export async function buildDocument(input: unknown, opts: BuildDocumentOptions = {}): Promise<BuildDocumentResult> {
  const parsed = parseDocumentSpec(input);
  if (!parsed.ok) {
    return { ok: false, stage: "spec", issues: parsed.issues, feedback: formatIssues(parsed.issues) };
  }
  const t0 = Date.now();
  const compiled = await compileDocument(parsed.spec, opts);
  let bytes = compiled.bytes;
  const warnings = [...parsed.warnings, ...compiled.warnings];
  const unsupported = opts.template ? docxTemplateUnsupported(parsed.spec) : null;
  const templated = opts.template
    ? unsupported
      ? { bytes, notes: [{ message: `The template was not applied: it cannot carry ${unsupported} yet, so the file uses the default look.` }] }
      : await applyDocxTemplate(bytes, opts.template, parsed.spec)
    : null;
  if (templated) bytes = templated.bytes;
  const compileMs = Date.now() - t0;
  const report = await validatePackage(bytes, "docx");
  return {
    ok: true,
    bytes,
    spec: parsed.spec,
    warnings,
    package: report,
    ms: { compile: compileMs },
    feedback: formatIssues(warnings),
    ...(templated ? { template: { notes: templated.notes.map((n) => n.message) } } : {}),
  };
}
