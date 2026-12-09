// Office files to plain text for a model.

export { DEFAULT_MAX_CHARS, detectKind, readText, type ReadOptions, type ReadResult } from "./read";
export type { HiddenFlags, ReadKind } from "./types";
export { DEFAULT_ZIP_LIMITS, OfficeReadError, type ReadErrorCode, type ZipLimits } from "./zip";
export { excelSerialText, formattedNumberText, numberText, percentText, shiftFormula, XLSX_MAX_ROWS } from "./xlsx";
// Low-level helpers other engine packages (office-style, templates in office-compile) parse untrusted files with.
export { isZip, openZip, type ZipArchive } from "./zip";
export { attr, decodeXml, parseTree, relationships, relsPathOf, type XmlNode } from "./xml";
