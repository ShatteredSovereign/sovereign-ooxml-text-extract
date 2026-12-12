/**
 * Dependency-free text extraction from .docx, .xlsx and .pptx files.
 *
 * @packageDocumentation
 */

export type {
  EmptyReason,
  EntrySkipReason,
  ExtractOptions,
  ExtractTextOptions,
  Extraction,
  OoxmlFormat,
  SkippedEntry,
} from "./types.js";
export { extractOoxml, extractOoxmlText } from "./extract.js";
