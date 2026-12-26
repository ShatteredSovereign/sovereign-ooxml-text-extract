/**
 * Flag catalog, deterministic integer scoring, deduplication and capping for review reports.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { EmptyReason } from "./types.js";
import type {
  ReviewCategory,
  ReviewFlag,
  ReviewFlagCode,
  ReviewLimits,
  ReviewLocation,
  ReviewReport,
  ReviewSeverity,
  ReviewTier,
  SuggestedAction,
} from "./reviewTypes.js";

/** Default review limits. */
export const DEFAULT_MAX_SAMPLES_PER_FLAG = 5;
/** Default maximum number of flags returned. */
export const DEFAULT_MAX_FLAGS = 100;
/** Default extra XML byte budget for the review scan (16 MiB). */
export const DEFAULT_MAX_REVIEW_XML_BYTES = 16 * 1024 * 1024;

/** Resolved integer limits for a review run. */
export interface ResolvedReviewLimits {
  readonly maxSamplesPerFlag: number;
  readonly maxFlags: number;
  readonly maxReviewXmlBytes: number;
}

interface CatalogEntry {
  readonly severity: ReviewSeverity;
  readonly category: ReviewCategory;
  readonly summary: string;
  readonly suggestedAction: SuggestedAction;
}

const SEVERITY_RANK: Readonly<Record<ReviewSeverity, number>> = {
  high: 0,
  warn: 1,
  info: 2,
};

const PENALTY: Readonly<Record<ReviewSeverity, { readonly first: number; readonly extra: number; readonly cap: number }>> = {
  high: { first: 40, extra: 5, cap: 60 },
  warn: { first: 12, extra: 2, cap: 24 },
  info: { first: 2, extra: 1, cap: 6 },
};

/** Fixed English summaries for `input_unreadable` by empty reason. */
export const UNREADABLE_SUMMARY: Readonly<Record<EmptyReason, string>> = {
  "not-a-zip": "Input is not a valid ZIP archive.",
  encrypted: "Input is an encrypted or legacy OLE Office container.",
  "no-text-parts": "Archive contains no readable text parts for this format.",
};

/** Constant metadata per flag code. Summaries are fixed English constants, never document text. */
const FLAG_ROWS: readonly string[] = [
  "input_unreadable|high|unreadable|human_review|Input could not be read as an Office document.",
  "part_skipped|high|unreadable|human_review|One or more document parts were skipped during extraction.",
  "duplicate_part|warn|unreadable|human_review|Archive contains duplicate copies of a document part; only the first copy was read.",
  "entry_limit_reached|high|truncation|increase_budget|Extraction stopped because the part count exceeded maxEntries.",
  "directory_incomplete|high|truncation|human_review|The ZIP central directory could not be walked completely, so later entries may be missing.",
  "output_truncated|high|truncation|increase_budget|Extracted text was cut short by maxOutputChars.",
  "embedded_image|warn|unextracted-content|vision_pass|Document contains embedded image media that is not extracted as text.",
  "embedded_object|high|unextracted-content|human_review|Document contains embedded OLE objects or nested files whose contents were not extracted.",
  "low_text_for_size|high|anomaly|vision_pass|Extracted text is unusually small relative to file size or media content, suggesting pasted scans.",
  "empty_text_unread_parts|warn|unextracted-content|human_review|Main document body has no text, while unread parts (such as headers, footers or footnotes) contain text.",
  "review_scan_incomplete|warn|truncation|increase_budget|Review scan reached maxReviewXmlBytes, so review flags may be incomplete.",
  "tracked_insertions|info|revisions|human_review|Document contains tracked insertions, which are included as accepted text.",
  "tracked_deletions|info|revisions|human_review|Document contains tracked deletions, which were omitted from extracted text.",
  "tracked_change_unresolved|warn|revisions|human_review|Document contains nested or unclosed tracked deletion markup whose text may have been included.",
  "comments_present|info|revisions|human_review|Document contains comments that are not included in extracted text.",
  "footnotes_not_read|warn|unextracted-content|human_review|Document contains footnotes with text that is not extracted.",
  "endnotes_not_read|warn|unextracted-content|human_review|Document contains endnotes with text that is not extracted.",
  "headers_footers_not_read|info|unextracted-content|none|Document contains headers or footers with text that is not extracted.",
  "hidden_text|warn|hidden-content|include_hidden|Document contains hidden text runs (w:vanish) that are included in extracted text.",
  "alt_chunk|warn|unextracted-content|human_review|Document contains imported altChunk content that is not extracted.",
  "floating_content|info|unextracted-content|vision_pass|Document contains drawings, pictures or embedded visual elements.",
  "table_structure_flattened|info|structure|human_review|Document contains tables whose cell paragraphs are flattened into lines.",
  "content_controls|info|structure|none|Document contains structured content controls whose wrapper metadata is not preserved.",
  "hidden_sheet|warn|hidden-content|include_hidden|Workbook contains a hidden worksheet whose text is included in extraction.",
  "very_hidden_sheet|warn|hidden-content|include_hidden|Workbook contains a veryHidden worksheet whose text is included in extraction.",
  "hidden_rows|info|hidden-content|include_hidden|Worksheet contains hidden rows whose text is included in extraction.",
  "hidden_columns|info|hidden-content|include_hidden|Worksheet contains hidden columns whose text is included in extraction.",
  "formula_no_cached_value|warn|formula|inspect_formulas|Worksheet contains formula cells with no cached value, emitted as blank fields.",
  "formula_error_value|high|formula|inspect_formulas|Worksheet contains cells with Excel formula error values.",
  "external_workbook_link|warn|formula|inspect_formulas|Workbook references external workbooks whose values cannot be verified locally.",
  "merged_cells|info|structure|human_review|Worksheet contains merged cell ranges where covered cells appear as empty fields.",
  "chart_or_drawing|info|unextracted-content|vision_pass|Workbook contains charts or drawings that are not extracted as text.",
  "unread_sheet_kind|warn|unextracted-content|human_review|Workbook contains chart, macro or dialog sheets that are not extracted.",
  "sheet_text_padding_capped|info|structure|human_review|Worksheet column-alignment padding reached its cap, so distant cells were packed together.",
  "unlisted_sheet|info|structure|human_review|Archive contains a worksheet part not listed in xl/workbook.xml.",
  "slide_image|warn|unextracted-content|vision_pass|Slide contains image elements whose visual content is not extracted as text.",
  "chart_or_diagram|warn|unextracted-content|vision_pass|Slide contains a chart or SmartArt diagram whose visual layout is not fully extracted.",
  "table_on_slide|info|structure|none|Slide contains a table whose cells are flattened into lines.",
  "hidden_slide|info|hidden-content|include_hidden|Presentation contains a hidden slide whose text is included in extraction.",
  "slide_order_differs|info|structure|human_review|Presentation slide order in ppt/presentation.xml differs from numeric slide file names.",
];

function buildFlagCatalog(): Readonly<Record<ReviewFlagCode, CatalogEntry>> {
  const out: Record<string, CatalogEntry> = {};
  for (const row of FLAG_ROWS) {
    const [code = "", severity = "warn", category = "anomaly", suggestedAction = "human_review", summary = ""] = row.split("|");
    out[code] = { severity: severity as ReviewSeverity, category: category as ReviewCategory, suggestedAction: suggestedAction as SuggestedAction, summary };
  }
  return out as Readonly<Record<ReviewFlagCode, CatalogEntry>>;
}

/** Constant metadata per flag code. */
export const FLAG_CATALOG: Readonly<Record<ReviewFlagCode, CatalogEntry>> = buildFlagCatalog();

/** Clamp a caller-supplied non-negative integer limit, falling back to `fallback`. */
function clampLimit(value: number | undefined, fallback: number): number {
  if (value === undefined || !Number.isFinite(value)) return fallback;
  return Math.max(0, Math.floor(value));
}

/** Resolve caller-supplied review limits with safe defaults. */
export function resolveReviewLimits(limits: ReviewLimits | undefined): ResolvedReviewLimits {
  return {
    maxSamplesPerFlag: clampLimit(limits?.maxSamplesPerFlag, DEFAULT_MAX_SAMPLES_PER_FLAG),
    maxFlags: clampLimit(limits?.maxFlags, DEFAULT_MAX_FLAGS),
    maxReviewXmlBytes: clampLimit(limits?.maxReviewXmlBytes, DEFAULT_MAX_REVIEW_XML_BYTES),
  };
}

/** Deterministic string key for sorting locations within the same flag code. */
function locationKey(loc: ReviewLocation): string {
  return String(loc.part);
}

/** Compare two flags for deterministic output ordering. */
function compareFlags(a: ReviewFlag, b: ReviewFlag): number {
  return (
    SEVERITY_RANK[a.severity] - SEVERITY_RANK[b.severity] ||
    a.code.localeCompare(b.code) ||
    locationKey(a.location).localeCompare(locationKey(b.location))
  );
}

/** Compute deterministic integer fidelity score from all detected flags (before maxFlags truncation). */
function computeScore(flags: readonly ReviewFlag[]): number {
  const byCode = new Map<ReviewFlagCode, { severity: ReviewSeverity; count: number }>();
  for (const flag of flags) {
    const existing = byCode.get(flag.code);
    if (existing === undefined) {
      byCode.set(flag.code, { severity: flag.severity, count: flag.count });
    } else {
      existing.count += flag.count;
    }
  }
  let totalPenalty = 0;
  for (const { severity, count } of byCode.values()) {
    const rule = PENALTY[severity];
    totalPenalty += Math.min(rule.cap, rule.first + rule.extra * Math.max(0, count - 1));
  }
  return Math.max(0, 100 - totalPenalty);
}

/** Compute triage tier from all detected flags, score and scan completeness. */
function computeTier(flags: readonly ReviewFlag[], score: number, scanIncomplete: boolean): ReviewTier {
  const REVIEW_REQUIRED_SCORE = 60;
  const REVIEW_RECOMMENDED_SCORE = 90;
  if (scanIncomplete || score < REVIEW_REQUIRED_SCORE || flags.some((flag) => flag.severity === "high")) {
    return "review_required";
  }
  if (score < REVIEW_RECOMMENDED_SCORE || flags.some((flag) => flag.severity === "warn")) {
    return "review_recommended";
  }
  return "clean";
}

/** Options for recording a flag occurrence into {@link ReviewCollector}. */
export interface AddFlagOptions {
  readonly count?: number;
  readonly severity?: ReviewSeverity;
  readonly summary?: string;
  readonly suggestedAction?: SuggestedAction;
  readonly samples?: readonly ReviewLocation[];
}

/** Collects, deduplicates, scores and caps review flags for one extraction. */
export class ReviewCollector {
  private readonly byKey = new Map<string, ReviewFlag>();
  private readonly limits: ResolvedReviewLimits;

  public constructor(limits: ResolvedReviewLimits) {
    this.limits = limits;
  }

  /** Record one or more occurrences of `code` in `scope`. */
  public add(
    code: ReviewFlagCode,
    scope: string,
    location: ReviewLocation,
    options: AddFlagOptions = {},
  ): void {
    const meta = FLAG_CATALOG[code];
    const severity = options.severity ?? meta.severity;
    const count = options.count ?? 1;
    const incomingSamples = options.samples ?? [location];
    const key = code + "\0" + scope;
    const existing = this.byKey.get(key);
    if (existing !== undefined) {
      existing.count += count;
      if (SEVERITY_RANK[severity] < SEVERITY_RANK[existing.severity]) {
        existing.severity = severity;
      }
      this.appendSamples(existing.samples, incomingSamples);
      return;
    }
    const samples: ReviewLocation[] = [];
    this.appendSamples(samples, incomingSamples);
    this.byKey.set(key, {
      code,
      severity,
      category: meta.category,
      location,
      samples,
      count,
      summary: options.summary ?? meta.summary,
      suggestedAction: options.suggestedAction ?? meta.suggestedAction,
    });
  }

  /** Raise the severity of all recorded flags with `code` to at least `severity`. */
  public promoteSeverity(code: ReviewFlagCode, severity: ReviewSeverity): void {
    for (const flag of this.byKey.values()) {
      if (flag.code === code && SEVERITY_RANK[severity] < SEVERITY_RANK[flag.severity]) {
        flag.severity = severity;
      }
    }
  }

  /** Build the final sorted, capped and scored {@link ReviewReport}. */
  public build(stats: ReviewReport["stats"], scanIncomplete: boolean): ReviewReport {
    const all = [...this.byKey.values()].sort(compareFlags);
    const fidelityScore = computeScore(all);
    const tier = computeTier(all, fidelityScore, scanIncomplete);
    const flags = all.slice(0, this.limits.maxFlags);
    const omitted: Partial<Record<ReviewFlagCode, number>> = {};
    for (const dropped of all.slice(this.limits.maxFlags)) {
      omitted[dropped.code] = (omitted[dropped.code] ?? 0) + 1;
    }
    return { version: 1, fidelityScore, tier, flags, omitted, scanIncomplete, stats };
  }

  private appendSamples(target: ReviewLocation[], incoming: readonly ReviewLocation[]): void {
    for (const sample of incoming) {
      if (target.length >= this.limits.maxSamplesPerFlag) break;
      target.push(sample);
    }
  }
}
