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
import { containerProblem, toBuffer } from "./input.js";
import { preparePartXml } from "./namespaces.js";
import { buildReviewReport } from "./review.js";
import type { InflatedSheet, InflatedSlide } from "./review.js";
import { workbookSheets } from "./workbook.js";
import type { WorkbookSheet } from "./workbook.js";
import { listDirectory, readEntry } from "./zip.js";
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
interface PartsState {
  readonly format: OoxmlFormat;
  readonly maxEntries: number;
  readonly maxXmlBytes: number;
  readonly maxCompressionRatio: number | undefined;
  readonly collectReview: boolean;
  readonly skippedEntries: SkippedEntry[];
  readonly chunks: string[];
  readonly captured: CapturedReview;
  readonly seen: Set<string>;
  shared: string[];
  used: number;
  read: number;
}

function captureForReview(state: PartsState, part: Part, xml: string, paddingCapped: boolean): void {
  if (state.format === "docx") state.captured.documentXml = xml;
  else if (state.format === "xlsx") state.captured.inflatedSheets.push({ part: part.entry.name, xml, paddingCapped });
  else if (part.kind.order[1] === 0) state.captured.inflatedSlides.push({ part: part.entry.name, slide: part.kind.order[0], xml });
}

function extractTextPart(state: PartsState, part: Part, xml: string): void {
  let paddingCapped = false;
  const onCap = state.collectReview && state.format === "xlsx" ? (): void => { paddingCapped = true; } : undefined;
  const kind = part.kind as Extract<PartKind, { kind: "text" }>;
  const text = kind.toText(xml, state.shared, TEXT_PER_XML_BYTE * state.maxXmlBytes, onCap);
  if (text === null) state.skippedEntries.push({ name: part.entry.name, reason: "size-limit" });
  else state.chunks.push(text);
  if (state.collectReview) captureForReview(state, part, xml, paddingCapped);
}

function processOnePart(zip: Buffer, part: Part, state: PartsState): void {
  const { entry, kind } = part;
  if (state.seen.has(entry.name)) { state.skippedEntries.push({ name: entry.name, reason: "duplicate" }); return; }
  const result = readEntry(zip, entry, state.maxXmlBytes - state.used, state.maxCompressionRatio);
  if ("skipped" in result) { state.skippedEntries.push({ name: entry.name, reason: result.skipped }); return; }
  state.seen.add(entry.name);
  state.read += 1;
  state.used += result.data.length;
  const xml = preparePartXml(result.data, state.format);
  if (xml === null) { state.skippedEntries.push({ name: entry.name, reason: "unsupported-encoding" }); return; }
  if (kind.kind === "shared-strings") state.shared = sharedStringTable(xml);
  else extractTextPart(state, part, xml);
}

/** Read the selected parts in order, within the entry and byte limits, recording skips. */
function readParts(zip: Buffer, parts: readonly Part[], format: OoxmlFormat, limits: Partial<ExtractOptions>): PartsRead {
  const state: PartsState = {
    format,
    maxEntries: limits.maxEntries ?? DEFAULT_MAX_ENTRIES,
    maxXmlBytes: limits.maxXmlBytes ?? DEFAULT_MAX_XML_BYTES,
    maxCompressionRatio: limits.maxCompressionRatio,
    collectReview: limits.review === true,
    skippedEntries: [],
    chunks: [],
    captured: { documentXml: null, inflatedSheets: [], inflatedSlides: [] },
    seen: new Set<string>(),
    shared: [],
    used: 0,
    read: 0,
  };
  for (const part of parts) {
    if (state.read >= state.maxEntries) break;
    processOnePart(zip, part, state);
  }
  return {
    chunks: state.chunks,
    read: state.read,
    skippedEntries: state.skippedEntries,
    stoppedEarly: state.read >= state.maxEntries && parts.length > state.read + state.skippedEntries.length,
    captured: state.captured,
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

  const listing = listDirectory(zip);
  const entries = listing.entries;
  const { parts, sheets } = selectParts(zip, entries, format);
  const { chunks, read, skippedEntries, stoppedEarly, captured } = readParts(zip, parts, format, limits);
  const { text, truncated } = assembleText(chunks, limits.maxOutputChars);
  const extraction = finishExtraction(text, truncated, stoppedEarly, {
    skippedEntries,
    read,
    directoryIncomplete: listing.incomplete,
  });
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

/** Diagnostics that decide whether an empty result is `no-text-parts` or an incomplete directory. */
interface FinishState {
  readonly skippedEntries: SkippedEntry[];
  readonly read: number;
  readonly directoryIncomplete: boolean;
}

/** Build the extraction result, recording an incomplete central directory when the walk stopped early. */
function finishExtraction(
  text: string,
  truncated: boolean,
  stoppedEarly: boolean,
  state: FinishState,
): Extraction {
  const extraction: Extraction = {
    text,
    truncated,
    entryLimitReached: stoppedEarly,
    skippedEntries: state.skippedEntries,
  };
  if (state.directoryIncomplete) extraction.directoryIncomplete = true;
  // No part for this format was found or read: say whether the archive simply has none.
  // An incomplete directory is not evidence that the archive has no text parts.
  if (text === "" && state.read === 0 && state.skippedEntries.length === 0 && !state.directoryIncomplete) {
    extraction.emptyReason = "no-text-parts";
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
    extraction.directoryIncomplete === true ||
    extraction.skippedEntries.length > 0 ||
    extraction.emptyReason !== undefined
  );
}

/**
 * Convenience wrapper around {@link extractOoxml} when only the text is wanted.
 *
 * Pass `onIncomplete` in `options` to be told when the text was cut short, the
 * part limit was reached, the central directory could not be walked completely,
 * parts were skipped, or the input was unreadable.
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
