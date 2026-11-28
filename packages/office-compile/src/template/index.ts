// Template inheritance: a compiled file moved into a template's package (Word,
// PowerPoint) or given a template's theme and styles (Excel). See each file's
// header for what is inherited and what is not.

export { applyDocxTemplate, type TemplateNote } from "./docx";
export { applyPptxTemplate, deckThemeFromTemplate, pickLayout } from "./pptx";
export { applyXlsxTemplate, workbookFontFromTemplate } from "./xlsx";
