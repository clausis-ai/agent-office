import { findOfficeTools, type OfficeTools, type PackageReport, renderToPngs, validatePackage } from "@vatsonai/office-render";
import { type DeckSpec, formatIssues, parseDeckSpec, type SpecIssue } from "@vatsonai/office-spec";
import { applyPptxTemplate, deckThemeFromTemplate } from "../template/pptx";
import { compileDeck, type CompileDeckOptions } from "./compile";

// The deck pipeline a tool calls: parse + check the model's spec, compile,
// validate the package and, when LibreOffice is installed, render one PNG per
// slide for the viewer and the look-and-fix loop. Spec warnings and the
// compiler's layout findings come back together as `feedback`.

export interface BuildDeckOptions extends CompileDeckOptions {
  /** "auto" (default): render when LibreOffice is found. "never": skip. "always": throw without it. */
  render?: "auto" | "always" | "never";
  /** PNG resolution for the slide renders. Default 80. */
  dpi?: number;
  /** Override tool discovery (tests); `null` means "not installed". */
  tools?: OfficeTools | null;
  timeoutMs?: number;
  /** A .pptx (or .potx) whose theme, master, layouts and slide size the deck inherits. */
  template?: Uint8Array;
}

export interface BuiltDeck {
  ok: true;
  bytes: Uint8Array;
  spec: DeckSpec;
  /** Spec warnings plus layout findings from the compiler. */
  warnings: SpecIssue[];
  package: PackageReport;
  /** One PNG per slide when rendered, else null. */
  slides: Uint8Array[] | null;
  ms: { compile: number; render: number };
  feedback: string;
  /** Present when a template was applied: the layouts used and what it could not provide. */
  template?: { notes: string[] };
}

export interface DeckSpecRejected {
  ok: false;
  stage: "spec";
  issues: SpecIssue[];
  feedback: string;
}

export type BuildDeckResult = BuiltDeck | DeckSpecRejected;

export async function buildDeck(input: unknown, opts: BuildDeckOptions = {}): Promise<BuildDeckResult> {
  const parsed = parseDeckSpec(input);
  if (!parsed.ok) {
    return { ok: false, stage: "spec", issues: parsed.issues, feedback: formatIssues(parsed.issues) };
  }
  // A template's fonts, colours and slide shape go into the spec, so charts and tables match it.
  const spec = opts.template ? { ...parsed.spec, ...deckThemeFromTemplate(opts.template, parsed.spec.theme) } : parsed.spec;

  const t0 = Date.now();
  const compiled = await compileDeck(spec, opts);
  const templated = opts.template ? await applyPptxTemplate(compiled.bytes, opts.template, spec) : null;
  const bytes = templated?.bytes ?? compiled.bytes;
  const compileMs = Date.now() - t0;
  const warnings = [...parsed.warnings, ...compiled.issues];
  const report = await validatePackage(bytes, "pptx");

  const mode = opts.render ?? "auto";
  const tools = mode === "never" ? null : opts.tools === undefined ? findOfficeTools() : opts.tools;
  if (mode === "always" && !tools) {
    throw new Error("LibreOffice is required for rendering but was not found");
  }
  let slides: Uint8Array[] | null = null;
  let renderMs = 0;
  if (tools) {
    const r = await renderToPngs(bytes, "pptx", { tools, locale: spec.lang, dpi: opts.dpi, timeoutMs: opts.timeoutMs });
    slides = r.pages;
    renderMs = r.ms;
    if (slides.length !== spec.slides.length) {
      warnings.push({
        path: "slides",
        severity: "warning",
        message: `Rendered ${slides.length} pages for ${spec.slides.length} slides`,
      });
    }
  }

  return {
    ok: true,
    bytes,
    spec,
    warnings,
    package: report,
    slides,
    ms: { compile: compileMs, render: renderMs },
    feedback: formatIssues(warnings),
    ...(templated ? { template: { notes: templated.notes.map((n) => n.message) } } : {}),
  };
}
