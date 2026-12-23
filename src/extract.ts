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
import { buildReviewReport } from "./review.js";
import type { InflatedSlide } from "./reviewPptx.js";
import type { InflatedSheet } from "./reviewXlsx.js";
import { dropAlternateFallbacks } from "./wordml.js";
import { stripComments } from "./xml.js";
import { workbookSheets } from "./workbook.js";
import type { WorkbookSheet } from "./workbook.js";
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

interface SelectedParts {
  readonly parts: Part[];
  readonly sheets: WorkbookSheet[];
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
function selectParts(zip: Buffer, entries: readonly ZipEntryMeta[], format: OoxmlFormat): SelectedParts {
  const parts: Part[] = [];
  for (const entry of entries) {
    const kind = classifyPart(format, entry.name);
    if (kind) parts.push({ entry, kind });
  }
  parts.sort((a, b) => compareParts(a.kind.order, b.kind.order));
  if (format !== "xlsx") return { parts, sheets: [] };
  const sheets = workbookSheets(zip, entries);
  return { parts: inWorkbookOrder(parts, sheets), sheets };
}

/**
 * `parts` (already in part-name order) rearranged so worksheets come in the order `xl/workbook.xml` lists
 * them. Worksheets the workbook does not list follow, in part-name order, so no sheet's text is lost.
 */
function inWorkbookOrder(parts: Part[], sheets: readonly WorkbookSheet[]): Part[] {
  if (sheets.length === 0) return parts;
  const rank = new Map(sheets.map((sheet, index) => [sheet.part, index]));
  const strings = parts.filter((part) => part.kind.kind === "shared-strings");
  const worksheets = parts.filter((part) => part.kind.kind === "text");
  const listed = worksheets.filter((part) => rank.has(part.entry.name));
  const unlisted = worksheets.filter((part) => !rank.has(part.entry.name));
  // A stable sort keeps part-name order between copies of one part and between unlisted sheets.
  listed.sort((a, b) => Number(rank.get(a.entry.name)) - Number(rank.get(b.entry.name)));
  return [...strings, ...listed, ...unlisted];
}

/** Review artifacts captured during part reading when `review: true` is requested. */
interface CapturedReview {
  documentXml: string | null;
  readonly inflatedSheets: InflatedSheet[];
  readonly inflatedSlides: InflatedSlide[];
}

/** What reading the selected parts produced. */
interface PartsRead {
  chunks: string[];
  read: number;
  skippedEntries: SkippedEntry[];
  stoppedEarly: boolean;
  captured: CapturedReview;
}

/** Record an inflated part for the optional review pass without re-inflating it later. */
function captureForReview(
  captured: CapturedReview,
  format: OoxmlFormat,
  part: Part,
  xml: string,
  paddingCapped: boolean,
): void {
  if (format === "docx") {
    captured.documentXml = xml;
  } else if (format === "xlsx") {
    captured.inflatedSheets.push({ part: part.entry.name, xml, paddingCapped });
  } else if (part.kind.order[1] === 0) {
    captured.inflatedSlides.push({ part: part.entry.name, slide: part.kind.order[0], xml });
  }
}

/** Convert one text part to text, recording skips and optional review artifacts. */
function extractTextPart(
  part: Part,
  xml: string,
  shared: readonly string[],
  format: OoxmlFormat,
  maxXmlBytes: number,
  collectReview: boolean,
  chunks: string[],
  skippedEntries: SkippedEntry[],
  captured: CapturedReview,
): void {
  let paddingCapped = false;
  const onCap = collectReview && format === "xlsx" ? (): void => { paddingCapped = true; } : undefined;
  const kind = part.kind as Extract<PartKind, { kind: "text" }>;
  const text = kind.toText(xml, shared, TEXT_PER_XML_BYTE * maxXmlBytes, onCap);
  if (text === null) skippedEntries.push({ name: part.entry.name, reason: "size-limit" });
  else chunks.push(text);
  if (collectReview) captureForReview(captured, format, part, xml, paddingCapped);
}

/** Read the selected parts in order, within the entry and byte limits, recording skips. */
function readParts(zip: Buffer, parts: readonly Part[], format: OoxmlFormat, limits: Partial<ExtractOptions>): PartsRead {
  const maxEntries = limits.maxEntries ?? DEFAULT_MAX_ENTRIES;
  const maxXmlBytes = limits.maxXmlBytes ?? DEFAULT_MAX_XML_BYTES;
  const collectReview = limits.review === true;
  const skippedEntries: SkippedEntry[] = [];
  const chunks: string[] = [];
  const captured: CapturedReview = { documentXml: null, inflatedSheets: [], inflatedSlides: [] };
  let shared: string[] = [];
  let used = 0;
  let read = 0;

  const seen = new Set<string>();
  for (const part of parts) {
    const { entry, kind } = part;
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
    else extractTextPart(part, xml, shared, format, maxXmlBytes, collectReview, chunks, skippedEntries, captured);
  }

  return {
    chunks,
    read,
    skippedEntries,
    stoppedEarly: read >= maxEntries && parts.length > read + skippedEntries.length,
    captured,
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
 * @param options - Optional limits and review flags.
 * @returns The text and what was skipped (plus `review` when `options.review` is true).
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
  if (zip === null) return emptyWithOptionalReview("not-a-zip", format, 0, limits);
  const problem = containerProblem(zip);
  if (problem !== null) return emptyWithOptionalReview(problem, format, zip.length, limits);

  const entries = listEntries(zip);
  const { parts, sheets } = selectParts(zip, entries, format);
  const { chunks, read, skippedEntries, stoppedEarly, captured } = readParts(zip, parts, format, limits);
  const { text, truncated } = assembleText(chunks, limits.maxOutputChars);
  const extraction: Extraction = {
    text,
    truncated,
    entryLimitReached: stoppedEarly,
    skippedEntries,
  };
  // No part for this format was found or read: say whether the archive simply has none.
  if (text === "" && read === 0 && skippedEntries.length === 0) extraction.emptyReason = "no-text-parts";
  if (limits.review === true) {
    extraction.review = buildReviewReport(
      extraction,
      {
        zip,
        entries,
        format,
        inputBytes: zip.length,
        partsRead: read,
        documentXml: captured.documentXml,
        workbookSheets: sheets,
        inflatedSheets: captured.inflatedSheets,
        inflatedSlides: captured.inflatedSlides,
      },
      limits.reviewLimits,
    );
  }
  return extraction;
}

/** An empty result that explains why the input could not be read, with optional review report. */
function emptyWithOptionalReview(
  reason: EmptyReason,
  format: OoxmlFormat,
  inputBytes: number,
  limits: Partial<ExtractOptions>,
): Extraction {
  const extraction: Extraction = {
    text: "",
    truncated: false,
    entryLimitReached: false,
    skippedEntries: [],
    emptyReason: reason,
  };
  if (limits.review === true) {
    extraction.review = buildReviewReport(
      extraction,
      {
        zip: null,
        entries: [],
        format,
        inputBytes,
        partsRead: 0,
        documentXml: null,
        workbookSheets: [],
        inflatedSheets: [],
        inflatedSlides: [],
      },
      limits.reviewLimits,
    );
  }
  return extraction;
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
 * Convenience wrapper around {@link extractOoxml} when only the text is wanted.
 *
 * Pass `onIncomplete` in `options` to be told when the text was cut short, the
 * part limit was reached, parts were skipped, or the input was unreadable.
 *
 * @param bytes - The file's contents.
 * @param format - Which format to read.
 * @param options - Optional limits and `onIncomplete` callback.
 */
export function extractOoxmlText(
  bytes: Uint8Array,
  format: OoxmlFormat,
  options: ExtractTextOptions = {},
): string {
  const extraction = extractOoxml(bytes, format, options);
  const { onIncomplete } = given(options);
  if (onIncomplete && isIncomplete(extraction)) onIncomplete(extraction);
  return extraction.text;
}
