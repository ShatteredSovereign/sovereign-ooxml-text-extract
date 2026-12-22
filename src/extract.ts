/**
 * Extraction entry points.
 *
 * @packageDocumentation
 */

import { classifyPart, compareParts, sharedStringTable } from "./formats.js";
import { assembleText } from "./output.js";
import type { PartKind } from "./formats.js";
import type {
  EmptyReason,
  ExtractOptions,
  ExtractTextOptions,
  Extraction,
  OoxmlFormat,
  SkippedEntry,
} from "./types.js";
import { decodeXml } from "./encoding.js";
import { containerProblem, toBuffer } from "./input.js";
import { withUsualPrefix } from "./namespaces.js";
import { dropAlternateFallbacks } from "./wordml.js";
import { stripComments } from "./xml.js";
import { workbookSheetOrder } from "./workbook.js";
import { listEntries, readEntry } from "./zip.js";
import type { ZipEntryMeta } from "./zip.js";

// A deck of 500 slides with speaker notes is 1,000 parts. The XML byte budget, not this count,
// is what bounds the work a hostile archive can cause.
const DEFAULT_MAX_ENTRIES = 1024;
const DEFAULT_MAX_XML_BYTES = 16 * 1024 * 1024;
// Text a part may produce, as a multiple of the XML budget. Plain text is never longer than the XML it
// comes from, but a spreadsheet's shared strings can be reused by any number of cells.
const TEXT_PER_XML_BYTE = 4;
const FORMATS: readonly string[] = ["docx", "xlsx", "pptx"];

interface Part {
  entry: ZipEntryMeta;
  kind: PartKind;
}

/**
 * `options` as given, or `{}` when a plain-JavaScript caller passed `null` or `undefined`.
 * The cast only widens the declared type to what can arrive at runtime.
 */
function given<T extends object>(options: T): Partial<T> {
  const value: unknown = options;
  return value === null || value === undefined ? {} : options;
}

/** Select the entries that hold text for `format`, in reading order. */
function selectParts(zip: Buffer, format: OoxmlFormat): Part[] {
  const parts: Part[] = [];
  for (const entry of listEntries(zip)) {
    const kind = classifyPart(format, entry.name);
    if (kind) parts.push({ entry, kind });
  }
  parts.sort((a, b) => compareParts(a.kind.order, b.kind.order));
  return format === "xlsx" ? inWorkbookOrder(zip, parts) : parts;
}

/**
 * `parts` (already in part-name order) rearranged so worksheets come in the order `xl/workbook.xml` lists
 * them. Worksheets the workbook does not list follow, in part-name order, so no sheet's text is lost.
 */
function inWorkbookOrder(zip: Buffer, parts: Part[]): Part[] {
  const order = workbookSheetOrder(zip, listEntries(zip));
  if (order.length === 0) return parts;
  const rank = new Map(order.map((name, index) => [name, index]));
  const strings = parts.filter((part) => part.kind.kind === "shared-strings");
  const sheets = parts.filter((part) => part.kind.kind === "text");
  const listed = sheets.filter((part) => rank.has(part.entry.name));
  const unlisted = sheets.filter((part) => !rank.has(part.entry.name));
  // A stable sort keeps part-name order between copies of one part and between unlisted sheets.
  listed.sort((a, b) => Number(rank.get(a.entry.name)) - Number(rank.get(b.entry.name)));
  return [...strings, ...listed, ...unlisted];
}

/** What reading the selected parts produced. */
interface PartsRead {
  chunks: string[];
  read: number;
  skippedEntries: SkippedEntry[];
  stoppedEarly: boolean;
}

/** Read the selected parts in order, within the entry and byte limits, recording skips. */
function readParts(zip: Buffer, parts: readonly Part[], format: OoxmlFormat, limits: Partial<ExtractOptions>): PartsRead {
  const maxEntries = limits.maxEntries ?? DEFAULT_MAX_ENTRIES;
  const maxXmlBytes = limits.maxXmlBytes ?? DEFAULT_MAX_XML_BYTES;
  const skippedEntries: SkippedEntry[] = [];
  const chunks: string[] = [];
  let shared: string[] = [];
  let used = 0;
  let read = 0;

  const seen = new Set<string>();
  for (const { entry, kind } of parts) {
    if (read >= maxEntries) break;
    // A part listed twice is read once, from its first copy; later copies are reported, not concatenated. A copy that could not be read does not count, so a readable later copy is still used.
    if (seen.has(entry.name)) {
      skippedEntries.push({ name: entry.name, reason: "duplicate" });
      continue;
    }
    const result = readEntry(zip, entry, maxXmlBytes - used, limits.maxCompressionRatio);
    if ("skipped" in result) {
      skippedEntries.push({ name: entry.name, reason: result.skipped });
      continue;
    }
    seen.add(entry.name);
    read += 1;
    used += result.data.length;
    const decoded = decodeXml(result.data);
    if (decoded === null) {
      skippedEntries.push({ name: entry.name, reason: "unsupported-encoding" });
      continue;
    }
    const xml = dropAlternateFallbacks(withUsualPrefix(stripComments(decoded), format));
    if (kind.kind === "shared-strings") shared = sharedStringTable(xml);
    else {
      const text = kind.toText(xml, shared, TEXT_PER_XML_BYTE * maxXmlBytes);
      if (text === null) skippedEntries.push({ name: entry.name, reason: "size-limit" });
      else chunks.push(text);
    }
  }

  return {
    chunks,
    read,
    skippedEntries,
    stoppedEarly: read >= maxEntries && parts.length > read + skippedEntries.length,
  };
}

/**
 * Extract the text of a `.docx`, `.xlsx` or `.pptx` file, with diagnostics.
 *
 * - **docx**: one line per paragraph; tabs and line breaks are kept.
 * - **xlsx**: one line per row with cells separated by tabs; shared strings,
 *   inline strings and raw cell values are read, formulas are not evaluated.
 *   Worksheets are read in the order the workbook lists them, or in numeric part-name order when the workbook does not say.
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
  // Callers in plain JavaScript can pass null; treat it as "no options".
  const limits = given(options);
  const zip = toBuffer(bytes);
  if (zip === null) return empty("not-a-zip");
  const problem = containerProblem(zip);
  if (problem !== null) return empty(problem);
  const parts = selectParts(zip, format);

  const { chunks, read, skippedEntries, stoppedEarly } = readParts(zip, parts, format, limits);
  const { text, truncated } = assembleText(chunks, limits.maxOutputChars);
  const extraction: Extraction = {
    text,
    truncated,
    entryLimitReached: stoppedEarly,
    skippedEntries,
  };
  // No part for this format was found or read: say whether the archive simply has none.
  if (text === "" && read === 0 && skippedEntries.length === 0) extraction.emptyReason = "no-text-parts";
  return extraction;
}

/** An empty result that explains why the input could not be read. */
function empty(reason: EmptyReason): Extraction {
  return { text: "", truncated: false, entryLimitReached: false, skippedEntries: [], emptyReason: reason };
}

/** True when `extraction`'s text is not the whole document. */
function isIncomplete(extraction: Extraction): boolean {
  return (
    extraction.truncated ||
    extraction.entryLimitReached ||
    extraction.skippedEntries.length > 0 ||
    extraction.emptyReason !== undefined
  );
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
  const { onIncomplete, ...limits } = given(options);
  const extraction = extractOoxml(bytes, format, limits);
  if (onIncomplete && isIncomplete(extraction)) onIncomplete(extraction);
  return extraction.text;
}
