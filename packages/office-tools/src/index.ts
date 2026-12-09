// The framework-free core of the Office tools, shared by @vatsonai/eve-office,
// @vatsonai/office-mcp and @vatsonai/ai-sdk-office: the eleven tools as
// functions over a ToolHost, their input schemas and descriptions, and the
// text the model sees for each result.

export { type CreateOptions, ironcalcResolveFrom, type ProvenanceOption, runCreateDeck, runCreateDocument, runCreateWorkbook, runWriteCsv } from "./create";
export { type EditApi, type EditInput, type EditKind, editInput, editResultText, type EditToolOutput, runEdit, runEditDeck, runEditDocument, runEditWorkbook } from "./edit";
export { assertOutputSize, kib, MAX_OUTPUT_BYTES, MAX_READ_BYTES, MEDIA_TYPES, type OutputKind, plural, safeFilename, withLocale } from "./files";
export { type Finding, formatFindingLines, MAX_FINDINGS, mergeFindings } from "./findings";
export { decodeBase64, PathNotAllowedError, readFileCapped, resolveAllowedFile, writeIntoDir } from "./fs";
export { EVE_GUIDE_HOST, GENERIC_GUIDE_HOST, type GuideHost, officeGuide } from "./guide";
export { folderHost, type FolderHostOptions, readInput, readStreamCapped, type Sandbox, sandboxHost, saveFile, type SavedFile, type ToolHost } from "./host";
export { DOCUMENT_IMAGE_TYPES, hostImages, loadTableRows, parseCsv } from "./inputs";
export {
  exportPdfResultText,
  type ExportPdfToolOutput,
  extractStyleResultText,
  type ExtractStyleOutput,
  type PreviewImage,
  type PreviewImageLimits,
  previewResultText,
  type PreviewToolFinding,
  type PreviewToolOutput,
  runExportPdf,
  runExtractStyle,
  runPreviewFile,
  runReadFile,
  type ReadTextOutput,
} from "./inspect";
export { compactJson, officePlaybooks, type Playbook, type PlaybookEdit, type PlaybookExample, playbookMarkdown, type PlaybookSkill } from "./playbooks";
export { type OfficeSkill, officeSkills } from "./skills";
export { type CreateOutput, createResultText, placeholdersIn, todayLine, withoutBracketFindings } from "./result";
export { type ReadKind, type ReadOptions, readResultText, type ReadTextResult, runReadText } from "./run";
export {
  createDeckInput,
  type CreateDeckInput,
  createDocumentInput,
  type CreateDocumentInput,
  createWorkbookInput,
  type CreateWorkbookInput,
  editDeckInput,
  editDocumentInput,
  editWorkbookInput,
  EVE_WORDING,
  exportPdfInput,
  type ExportPdfInput,
  extractStyleInput,
  type ExtractStyleInput,
  GENERIC_WORDING,
  previewFileInput,
  type PreviewFileInput,
  readChangesInput,
  readFormulasInput,
  readKindInput,
  readTextInput,
  type ReadTextInput,
  TOOL_NAMES,
  toolDescription,
  type ToolName,
  type ToolWording,
  writeCsvInput,
  type WriteCsvInput,
} from "./schemas";
export { deckPieces, documentPieces, loadTemplate, MAX_TEMPLATE_BYTES, templateLine, workbookPieces, writingFindings } from "./style";
