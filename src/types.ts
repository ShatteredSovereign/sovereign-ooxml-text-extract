/**
 * Public types for text extraction.
 *
 * @packageDocumentation
 */

import type { ReviewLimits, ReviewReport } from "./reviewTypes.js";

/** The Office Open XML formats this package can read. */
export type OoxmlFormat = "docx" | "xlsx" | "pptx";

/** Limits that protect against oversized or malicious archives. */
export interface ExtractOptions {
  /** Maximum number of XML parts to read. Default: 1,024. */
  maxEntries?: number;
  /** Maximum total uncompressed XML, in bytes, across all parts. Default: 16 MiB. */
  maxXmlBytes?: number;
  /**
   * Maximum length of the text returned, in UTF-16 code units (the unit of `string.length`). Default: no
   * limit. The cut never splits an emoji or other astral character, so the text can be one unit
   * shorter than the limit but is always well-formed.
   */
  maxOutputChars?: number;
  /**
   * Optional zip-bomb check on each part's compression ratio (inflated bytes divided by compressed
   * bytes), applied only to parts that inflate to 1 MiB or more. Default: off. There is no safe
   * default, because legitimate XML can compress about 1,000:1 (a paragraph of spaces, or many empty
   * paragraphs), close to deflate's maximum of about 1,032:1. `maxXmlBytes` bounds the cost either way.
   * Parts over the ratio are skipped with reason `compression-ratio`.
   */
  maxCompressionRatio?: number;
  /** Add the deterministic fidelity report as `review`. Default: false. */
  review?: boolean;
  /** Review-scan limits. Only used when `review` is true. */
  reviewLimits?: ReviewLimits;
}

/** Options for the text-only entry point, which has no result object to carry diagnostics. */
export interface ExtractTextOptions extends ExtractOptions {
  /**
   * Called once, before the text is returned, when the text is not the whole document:
   * `maxOutputChars` cut it short, `maxEntries` left parts unread, the central directory
   * could not be walked completely, or entries were skipped.
   * It receives the same diagnostics `extractOoxml` returns, text included.
   */
  onIncomplete?: (extraction: Extraction) => void;
}

/** Why an archive entry was not read. */
export type EntrySkipReason =
  /**
   * The entry would exceed `maxXmlBytes`, or declares or inflates beyond it. Also a worksheet whose text
   * would be more than four times `maxXmlBytes` (shared strings let a small sheet repeat a large string).
   */
  | "size-limit"
  /** The entry's compressed data is corrupt. */
  | "inflate-error"
  /** The entry uses a compression method other than stored or deflate. */
  | "unsupported-compression"
  /** The entry is encrypted. */
  | "encrypted"
  /** The part is UTF-32, which is not decoded. UTF-8 and UTF-16 are. */
  | "unsupported-encoding"
  /** A later copy of a part that is listed more than once; only the first copy is read. */
  | "duplicate"
  /** The entry inflated to more than `maxCompressionRatio` times its compressed size. */
  | "compression-ratio"
  /**
   * The entry name is not a plain relative path, or the ZIP metadata marks it as a
   * symlink, directory or other non-regular file. The payload is not read.
   */
  | "unsafe-entry";

/** Why a result has no text, when the input itself explains it. */
export type EmptyReason =
  /** The input is not a ZIP archive (or not bytes at all). */
  | "not-a-zip"
  /**
   * The input is an OLE compound file: a password-protected `.docx`, `.xlsx` or `.pptx`,
   * or a legacy `.doc`, `.xls` or `.ppt`. Neither can be read.
   */
  | "encrypted"
  /** The input is a ZIP archive, but it holds no readable parts for the requested format. */
  | "no-text-parts";

/** An entry that was found but not read. */
export interface SkippedEntry {
  /** The entry's path inside the archive. */
  name: string;
  /** Why it was skipped. */
  reason: EntrySkipReason;
}

/** The result of an extraction, with diagnostics. */
export interface Extraction {
  /** The extracted text. */
  text: string;
  /** True when `maxOutputChars` cut the text short. */
  truncated: boolean;
  /** True when more matching parts existed than `maxEntries` allowed. */
  entryLimitReached: boolean;
  /**
   * True when the archive's end record named a central directory that could not be
   * walked to the declared entry count and size. Entries read before the stop are
   * still returned; later entries may be missing. Absent when the directory was
   * complete or the archive had no end record.
   */
  directoryIncomplete?: boolean;
  /** Entries that matched but could not be read. */
  skippedEntries: SkippedEntry[];
  /**
   * Set only when `text` is empty and the input explains why: it is not a ZIP archive, it is an
   * encrypted or legacy Office container, or it has no readable parts for the format. Absent when
   * the document was read and simply contains no text.
   */
  emptyReason?: EmptyReason;
  /** Deterministic fidelity report. Present only when `review: true` was passed. */
  review?: ReviewReport;
}
