/**
 * Extraction entry points.
 *
 * @packageDocumentation
 */

import { classifyPart, compareParts, sharedStringTable } from "./formats.js";
import { assembleText } from "./output.js";
import type { PartKind } from "./formats.js";
import type { ExtractOptions, ExtractTextOptions, Extraction, OoxmlFormat, SkippedEntry } from "./types.js";
import { stripComments } from "./xml.js";
import { listEntries, readEntry } from "./zip.js";
import type { ZipEntryMeta } from "./zip.js";

// A deck of 500 slides with speaker notes is 1,000 parts. The XML byte budget, not this count,
// is what bounds the work a hostile archive can cause.
const DEFAULT_MAX_ENTRIES = 1024;
const DEFAULT_MAX_XML_BYTES = 16 * 1024 * 1024;
const FORMATS: readonly string[] = ["docx", "xlsx", "pptx"];

interface Part {
  entry: ZipEntryMeta;
  kind: PartKind;
}

/** Select the entries that hold text for `format`, in reading order. */
function selectParts(zip: Buffer, format: OoxmlFormat): Part[] {
  const parts: Part[] = [];
  for (const entry of listEntries(zip)) {
    const kind = classifyPart(format, entry.name);
    if (kind) parts.push({ entry, kind });
  }
  return parts.sort((a, b) => compareParts(a.kind.order, b.kind.order));
}

/**
 * Extract the text of a `.docx`, `.xlsx` or `.pptx` file, with diagnostics.
 *
 * - **docx**: one line per paragraph; tabs and line breaks are kept.
 * - **xlsx**: one line per row with cells separated by tabs; shared strings,
 *   inline strings and raw cell values are read, formulas are not evaluated.
 *   Worksheets are read in numeric order.
 * - **pptx**: one line per paragraph, slides in numeric order, each slide
 *   followed by its speaker notes.
 *
 * Reading stops at the limits in `options`. Corrupt, encrypted or oversized
 * entries are skipped and listed in `skippedEntries`. Malformed archives
 * produce empty text, not an exception.
 *
 * @param bytes - The file's contents.
 * @param format - Which format to read.
 * @param options - Optional limits.
 * @returns The text and what was skipped.
 * @throws {TypeError} When `format` is not `docx`, `xlsx` or `pptx`.
 */
export function extractOoxml(
  bytes: Uint8Array,
  format: OoxmlFormat,
  options: ExtractOptions = {},
): Extraction {
  if (!FORMATS.includes(format)) {
    throw new TypeError(`Unsupported format "${format as string}". Expected docx, xlsx or pptx.`);
  }
  const maxEntries = options.maxEntries ?? DEFAULT_MAX_ENTRIES;
  const maxXmlBytes = options.maxXmlBytes ?? DEFAULT_MAX_XML_BYTES;
  const zip = Buffer.from(bytes);
  const parts = selectParts(zip, format);

  const skippedEntries: SkippedEntry[] = [];
  const chunks: string[] = [];
  let shared: string[] = [];
  let used = 0;
  let read = 0;

  for (const { entry, kind } of parts) {
    if (read >= maxEntries) break;
    const result = readEntry(zip, entry, maxXmlBytes - used);
    if ("skipped" in result) {
      skippedEntries.push({ name: entry.name, reason: result.skipped });
      continue;
    }
    read += 1;
    used += result.data.length;
    const xml = stripComments(result.data.toString("utf8"));
    if (kind.kind === "shared-strings") shared = sharedStringTable(xml);
    else chunks.push(kind.toText(xml, shared));
  }

  const { text, truncated } = assembleText(chunks, options.maxOutputChars);
  return {
    text,
    truncated,
    entryLimitReached: read >= maxEntries && parts.length > read + skippedEntries.length,
    skippedEntries,
  };
}

/** True when `extraction`'s text is not the whole document. */
function isIncomplete(extraction: Extraction): boolean {
  return extraction.truncated || extraction.entryLimitReached || extraction.skippedEntries.length > 0;
}

/**
 * Extract the text of a `.docx`, `.xlsx` or `.pptx` file.
 *
 * Convenience wrapper around {@link extractOoxml} for callers that only need the
 * text. See that function for the output format, limits and error behaviour. Pass
 * `onIncomplete` to learn when a limit or a skipped entry made the text partial;
 * without it, a partial result looks the same as a complete one.
 *
 * @param bytes - The file's contents.
 * @param format - Which format to read.
 * @param options - Optional limits, and the `onIncomplete` callback.
 * @returns The extracted text.
 */
export function extractOoxmlText(
  bytes: Uint8Array,
  format: OoxmlFormat,
  options: ExtractTextOptions = {},
): string {
  const { onIncomplete, ...limits } = options;
  const extraction = extractOoxml(bytes, format, limits);
  if (onIncomplete && isIncomplete(extraction)) onIncomplete(extraction);
  return extraction.text;
}
