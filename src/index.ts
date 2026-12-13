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

export { buildFeedbackReport, detectContext, feedbackUrl, redactText } from "./feedback.js";
export type {
  FeedbackContext,
  FeedbackField,
  FeedbackInput,
  FeedbackKind,
  FeedbackLink,
  FeedbackReport,
  FeedbackUrlOptions,
  RedactOptions,
} from "./feedback.js";
