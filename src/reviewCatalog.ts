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
export const FLAG_CATALOG: Readonly<Record<ReviewFlagCode, CatalogEntry>> = {
  input_unreadable: {
    severity: "high",
    category: "unreadable",
    summary: "Input could not be read as an Office document.",
    suggestedAction: "human_review",
  },
  part_skipped: {
    severity: "high",
    category: "unreadable",
    summary: "One or more document parts were skipped during extraction.",
    suggestedAction: "human_review",
  },
  duplicate_part: {
    severity: "warn",
    category: "unreadable",
    summary: "Archive contains duplicate copies of a document part; only the first copy was read.",
    suggestedAction: "human_review",
  },
  entry_limit_reached: {
    severity: "high",
    category: "truncation",
    summary: "Extraction stopped because the part count exceeded maxEntries.",
    suggestedAction: "increase_budget",
  },
  output_truncated: {
    severity: "high",
    category: "truncation",
    summary: "Extracted text was cut short by maxOutputChars.",
    suggestedAction: "increase_budget",
  },
  embedded_image: {
    severity: "warn",
    category: "unextracted-content",
    summary: "Document contains embedded image media that is not extracted as text.",
    suggestedAction: "vision_pass",
  },
  embedded_object: {
    severity: "high",
    category: "unextracted-content",
    summary: "Document contains embedded OLE objects or nested files whose contents were not extracted.",
    suggestedAction: "human_review",
  },
  low_text_for_size: {
    severity: "high",
    category: "anomaly",
    summary: "Extracted text is unusually small relative to file size or media content, suggesting pasted scans.",
    suggestedAction: "vision_pass",
  },
  empty_text_unread_parts: {
    severity: "warn",
    category: "unextracted-content",
    summary: "Main document body has no text, while unread parts (such as headers, footers or footnotes) contain text.",
    suggestedAction: "human_review",
  },
  review_scan_incomplete: {
    severity: "warn",
    category: "truncation",
    summary: "Review scan reached maxReviewXmlBytes, so review flags may be incomplete.",
    suggestedAction: "increase_budget",
  },
  tracked_insertions: {
    severity: "info",
    category: "revisions",
    summary: "Document contains tracked insertions, which are included as accepted text.",
    suggestedAction: "human_review",
  },
  tracked_deletions: {
    severity: "info",
    category: "revisions",
    summary: "Document contains tracked deletions, which were omitted from extracted text.",
    suggestedAction: "human_review",
  },
  tracked_change_unresolved: {
    severity: "warn",
    category: "revisions",
    summary: "Document contains nested or unclosed tracked deletion markup whose text may have been included.",
    suggestedAction: "human_review",
  },
  comments_present: {
    severity: "info",
    category: "revisions",
    summary: "Document contains comments that are not included in extracted text.",
    suggestedAction: "human_review",
  },
  footnotes_not_read: {
    severity: "warn",
    category: "unextracted-content",
    summary: "Document contains footnotes with text that is not extracted.",
    suggestedAction: "human_review",
  },
  endnotes_not_read: {
    severity: "warn",
    category: "unextracted-content",
    summary: "Document contains endnotes with text that is not extracted.",
    suggestedAction: "human_review",
  },
  headers_footers_not_read: {
    severity: "info",
    category: "unextracted-content",
    summary: "Document contains headers or footers with text that is not extracted.",
    suggestedAction: "none",
  },
  hidden_text: {
    severity: "warn",
    category: "hidden-content",
    summary: "Document contains hidden text runs (w:vanish) that are included in extracted text.",
    suggestedAction: "include_hidden",
  },
  alt_chunk: {
    severity: "warn",
    category: "unextracted-content",
    summary: "Document contains imported altChunk content that is not extracted.",
    suggestedAction: "human_review",
  },
  floating_content: {
    severity: "info",
    category: "unextracted-content",
    summary: "Document contains drawings, pictures or embedded visual elements.",
    suggestedAction: "vision_pass",
  },
  table_structure_flattened: {
    severity: "info",
    category: "structure",
    summary: "Document contains tables whose cell paragraphs are flattened into lines.",
    suggestedAction: "human_review",
  },
  content_controls: {
    severity: "info",
    category: "structure",
    summary: "Document contains structured content controls whose wrapper metadata is not preserved.",
    suggestedAction: "none",
  },
  hidden_sheet: {
    severity: "warn",
    category: "hidden-content",
    summary: "Workbook contains a hidden worksheet whose text is included in extraction.",
    suggestedAction: "include_hidden",
  },
  very_hidden_sheet: {
    severity: "warn",
    category: "hidden-content",
    summary: "Workbook contains a veryHidden worksheet whose text is included in extraction.",
    suggestedAction: "include_hidden",
  },
  hidden_rows: {
    severity: "info",
    category: "hidden-content",
    summary: "Worksheet contains hidden rows whose text is included in extraction.",
    suggestedAction: "include_hidden",
  },
  hidden_columns: {
    severity: "info",
    category: "hidden-content",
    summary: "Worksheet contains hidden columns whose text is included in extraction.",
    suggestedAction: "include_hidden",
  },
  formula_no_cached_value: {
    severity: "warn",
    category: "formula",
    summary: "Worksheet contains formula cells with no cached value, emitted as blank fields.",
    suggestedAction: "inspect_formulas",
  },
  formula_error_value: {
    severity: "high",
    category: "formula",
    summary: "Worksheet contains cells with Excel formula error values.",
    suggestedAction: "inspect_formulas",
  },
  external_workbook_link: {
    severity: "warn",
    category: "formula",
    summary: "Workbook references external workbooks whose values cannot be verified locally.",
    suggestedAction: "inspect_formulas",
  },
  merged_cells: {
    severity: "info",
    category: "structure",
    summary: "Worksheet contains merged cell ranges where covered cells appear as empty fields.",
    suggestedAction: "human_review",
  },
  chart_or_drawing: {
    severity: "info",
    category: "unextracted-content",
    summary: "Workbook contains charts or drawings that are not extracted as text.",
    suggestedAction: "vision_pass",
  },
  unread_sheet_kind: {
    severity: "warn",
    category: "unextracted-content",
    summary: "Workbook contains chart, macro or dialog sheets that are not extracted.",
    suggestedAction: "human_review",
  },
  sheet_text_padding_capped: {
    severity: "info",
    category: "structure",
    summary: "Worksheet column-alignment padding reached its cap, so distant cells were packed together.",
    suggestedAction: "human_review",
  },
  unlisted_sheet: {
    severity: "info",
    category: "structure",
    summary: "Archive contains a worksheet part not listed in xl/workbook.xml.",
    suggestedAction: "human_review",
  },
  slide_image: {
    severity: "warn",
    category: "unextracted-content",
    summary: "Slide contains image elements whose visual content is not extracted as text.",
    suggestedAction: "vision_pass",
  },
  chart_or_diagram: {
    severity: "warn",
    category: "unextracted-content",
    summary: "Slide contains a chart or SmartArt diagram whose visual layout is not fully extracted.",
    suggestedAction: "vision_pass",
  },
  table_on_slide: {
    severity: "info",
    category: "structure",
    summary: "Slide contains a table whose cells are flattened into lines.",
    suggestedAction: "none",
  },
  hidden_slide: {
    severity: "info",
    category: "hidden-content",
    summary: "Presentation contains a hidden slide whose text is included in extraction.",
    suggestedAction: "include_hidden",
  },
  slide_order_differs: {
    severity: "info",
    category: "structure",
    summary: "Presentation slide order in ppt/presentation.xml differs from numeric slide file names.",
    suggestedAction: "human_review",
  },
};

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
  if (scanIncomplete || score < 60 || flags.some((flag) => flag.severity === "high")) {
    return "review_required";
  }
  if (score < 90 || flags.some((flag) => flag.severity === "warn")) {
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
