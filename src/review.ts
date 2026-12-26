/**
 * Orchestrator for deterministic extraction review reports.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import { ReviewXmlReader } from "./reviewBudget.js";
import { resolveReviewLimits, ReviewCollector, UNREADABLE_SUMMARY } from "./reviewCatalog.js";
import { scanDocxReview } from "./reviewDocx.js";
import { scanPptxReview } from "./reviewPptx.js";
import type { InflatedSlide } from "./reviewPptx.js";
export type { InflatedSlide };
import { scanXlsxReview } from "./reviewXlsx.js";
import type { InflatedSheet } from "./reviewXlsx.js";
export type { InflatedSheet };
import type { ReviewLimits, ReviewReport } from "./reviewTypes.js";
import type { Extraction, OoxmlFormat } from "./types.js";
import type { WorkbookSheet } from "./workbook.js";
import type { ZipEntryMeta } from "./zip.js";

const IMAGE_MEDIA = /^(?:word|xl|ppt)\/media\/.+\.(?:png|jpe?g|gif|tiff?|bmp|emf|wmf)$/i;
const EMBEDDED_OBJECT = /^(?:word|xl|ppt)\/embeddings\/.+/;
const LOW_TEXT_MIN_BYTES = 200 * 1024;
const LOW_TEXT_CHARS_PER_KIB = 5;

/** Artifacts captured during extraction so the review pass avoids re-inflating already-read parts. */
export interface ReviewContext {
  readonly zip: Buffer | null;
  readonly entries: readonly ZipEntryMeta[];
  readonly format: OoxmlFormat;
  readonly inputBytes: number;
  readonly partsRead: number;
  readonly documentXml: string | null;
  readonly workbookSheets: readonly WorkbookSheet[];
  readonly inflatedSheets: readonly InflatedSheet[];
  readonly inflatedSlides: readonly InflatedSlide[];
}

/** Record package-level flags derived from Extraction diagnostics. */
function recordSkippedEntry(skipped: { name: string; reason: string }, collector: ReviewCollector): void {
  if (skipped.reason === "duplicate") {
    collector.add("duplicate_part", "package", { format: "package", part: skipped.name });
    return;
  }
  const action = skipped.reason === "size-limit" || skipped.reason === "compression-ratio" ? "increase_budget" : "human_review";
  collector.add("part_skipped", "package", { format: "package", part: skipped.name }, { suggestedAction: action });
}

function recordExtractionDiagnostics(extraction: Extraction, collector: ReviewCollector): void {
  if (extraction.emptyReason !== undefined) {
    collector.add("input_unreadable", "package", { format: "package" }, { summary: UNREADABLE_SUMMARY[extraction.emptyReason] });
  }
  for (const skipped of extraction.skippedEntries) recordSkippedEntry(skipped, collector);
  if (extraction.entryLimitReached) collector.add("entry_limit_reached", "package", { format: "package" });
  if (extraction.directoryIncomplete === true) collector.add("directory_incomplete", "package", { format: "package" });
  if (extraction.truncated) collector.add("output_truncated", "package", { format: "package" });
}

/** Scan ZIP directory entries for embedded images and embedded OLE objects; return media stats. */
function scanPackageMedia(
  entries: readonly ZipEntryMeta[],
  collector: ReviewCollector,
): { mediaCount: number; mediaBytes: number } {
  let mediaCount = 0;
  let mediaBytes = 0;
  for (const entry of entries) {
    if (IMAGE_MEDIA.test(entry.name)) {
      mediaCount += 1;
      mediaBytes += entry.uncompressedSize;
      collector.add("embedded_image", "package", { format: "package", part: entry.name });
    } else if (EMBEDDED_OBJECT.test(entry.name)) {
      collector.add("embedded_object", "package", { format: "package", part: entry.name });
    }
  }
  return { mediaCount, mediaBytes };
}

/** Run the format-specific review pass when the archive was readable. */
interface FormatScanInput {
  readonly zip: Buffer;
  readonly context: ReviewContext;
  readonly collector: ReviewCollector;
  readonly reader: ReviewXmlReader;
  readonly maxSamples: number;
}

function scanFormatReview({ zip, context, collector, reader, maxSamples }: FormatScanInput): boolean {
  if (context.format === "docx") {
    return scanDocxReview({ zip, entries: context.entries, documentXml: context.documentXml, collector, reader });
  }
  if (context.format === "xlsx") {
    scanXlsxReview({ entries: context.entries, sheets: context.workbookSheets, inflatedSheets: context.inflatedSheets, collector, maxSamples });
    return false;
  }
  scanPptxReview({ zip, entries: context.entries, slides: context.inflatedSlides, collector, reader });
  return false;
}

/** Build the deterministic ReviewReport for a completed extraction. */
const BYTES_PER_KIB = 1024;

function checkLowTextForSize(
  extraction: Extraction,
  inputBytes: number,
  stats: { textChars: number; mediaCount: number },
  collector: ReviewCollector,
): void {
  if (extraction.emptyReason !== undefined) return;
  const isLargeLowText = inputBytes >= LOW_TEXT_MIN_BYTES && stats.textChars * BYTES_PER_KIB < LOW_TEXT_CHARS_PER_KIB * inputBytes;
  if (isLargeLowText || (stats.textChars === 0 && stats.mediaCount > 0)) {
    collector.add("low_text_for_size", "package", { format: "package" });
    collector.promoteSeverity("embedded_image", "high");
  }
}

/** Build the deterministic ReviewReport for a completed extraction. */
export function buildReviewReport(
  extraction: Extraction,
  context: ReviewContext,
  limitsOption: ReviewLimits | undefined,
): ReviewReport {
  const limits = resolveReviewLimits(limitsOption);
  const collector = new ReviewCollector(limits);
  const reader = new ReviewXmlReader(limits.maxReviewXmlBytes);

  recordExtractionDiagnostics(extraction, collector);
  const { mediaCount, mediaBytes } = scanPackageMedia(context.entries, collector);

  const textChars = extraction.text.length;
  checkLowTextForSize(extraction, context.inputBytes, { textChars, mediaCount }, collector);

  const hasUnreadTextParts =
    extraction.emptyReason === undefined &&
    context.zip !== null &&
    scanFormatReview({ zip: context.zip, context, collector, reader, maxSamples: limits.maxSamplesPerFlag });

  if (extraction.text === "" && extraction.emptyReason === undefined && hasUnreadTextParts) {
    collector.add("empty_text_unread_parts", "package", { format: "package" });
  }
  if (reader.incomplete) {
    collector.add("review_scan_incomplete", "package", { format: "package" });
  }

  return collector.build(
    {
      inputBytes: context.inputBytes,
      textChars,
      partsRead: context.partsRead,
      mediaBytes,
    },
    reader.incomplete,
  );
}
