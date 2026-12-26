/**
 * Public types for deterministic extraction review flags and fidelity scoring.
 *
 * @packageDocumentation
 */

/** Bounds on the review scan and the size of the returned report. */
export interface ReviewLimits {
  /** Most sample locations kept per flag. Default: 5. */
  maxSamplesPerFlag?: number;
  /** Most flags returned. Default: 100; overflow is summarised in `review.omitted`. */
  maxFlags?: number;
  /** Most extra XML bytes the review scan may inflate beyond what extraction read. Default: 16 MiB. */
  maxReviewXmlBytes?: number;
}

/** Overall triage tier for an extraction. */
export type ReviewTier = "clean" | "review_recommended" | "review_required";

/** Severity of an individual review flag. */
export type ReviewSeverity = "info" | "warn" | "high";

/** High-level category describing why a flag was raised. */
export type ReviewCategory =
  | "unextracted-content"
  | "hidden-content"
  | "formula"
  | "structure"
  | "revisions"
  | "truncation"
  | "unreadable"
  | "anomaly";

/** Recommended downstream action for an agent or human reviewer. */
export type SuggestedAction =
  | "vision_pass"
  | "human_review"
  | "increase_budget"
  | "inspect_formulas"
  | "include_hidden"
  | "none";

/** Where a review flag was observed inside the archive or document. */
export type ReviewLocation =
  | {
      /** Package-level location. */
      format: "package";
      /** Archive part path, when applicable. */
      part?: string;
    }
  | {
      /** WordprocessingML location. */
      format: "docx";
      /** Archive part path. */
      part: string;
      /** One-based outer paragraph index. */
      paragraph?: number;
      /** One-based table index. */
      table?: number;
      /** One-based row index. */
      row?: number;
      /** One-based cell index. */
      cell?: number;
    }
  | {
      /** SpreadsheetML location. */
      format: "xlsx";
      /** Archive part path. */
      part: string;
      /** Sheet display name from the workbook, when known. */
      sheet?: string;
      /** Single cell reference such as `D2`. */
      cell?: string;
      /** Cell range such as `A5:C5` or `D2:D900`. */
      range?: string;
      /** Collapsed row numbers such as `5:9`. */
      rows?: string;
      /** Collapsed column letters such as `C:D`. */
      columns?: string;
    }
  | {
      /** PresentationML location. */
      format: "pptx";
      /** Archive part path. */
      part: string;
      /** Slide number from `slideN.xml`. */
      slide?: number;
      /** Shape identifier, when known. */
      shape?: string;
    };

/** Machine-readable code for every deterministic review flag. */
export type ReviewFlagCode =
  | "input_unreadable"
  | "part_skipped"
  | "duplicate_part"
  | "entry_limit_reached"
  | "directory_incomplete"
  | "output_truncated"
  | "embedded_image"
  | "embedded_object"
  | "low_text_for_size"
  | "empty_text_unread_parts"
  | "review_scan_incomplete"
  | "tracked_insertions"
  | "tracked_deletions"
  | "tracked_change_unresolved"
  | "comments_present"
  | "footnotes_not_read"
  | "endnotes_not_read"
  | "headers_footers_not_read"
  | "hidden_text"
  | "alt_chunk"
  | "floating_content"
  | "table_structure_flattened"
  | "content_controls"
  | "hidden_sheet"
  | "very_hidden_sheet"
  | "hidden_rows"
  | "hidden_columns"
  | "formula_no_cached_value"
  | "formula_error_value"
  | "external_workbook_link"
  | "merged_cells"
  | "chart_or_drawing"
  | "unread_sheet_kind"
  | "sheet_text_padding_capped"
  | "unlisted_sheet"
  | "slide_image"
  | "chart_or_diagram"
  | "table_on_slide"
  | "hidden_slide"
  | "slide_order_differs";

/** One deduplicated review signal within a scope (sheet, part or package). */
export interface ReviewFlag {
  /** Machine-readable flag code. */
  code: ReviewFlagCode;
  /** Severity of this flag. */
  severity: ReviewSeverity;
  /** Category of this flag. */
  category: ReviewCategory;
  /** Where it was first seen. */
  location: ReviewLocation;
  /** Up to `maxSamplesPerFlag` locations, in document order, including `location`. */
  samples: ReviewLocation[];
  /** How many occurrences were found in this scope. */
  count: number;
  /** Fixed English explanation for this code (never copied from the document). */
  summary: string;
  /** Recommended next step for an agent or reviewer. */
  suggestedAction: SuggestedAction;
}

/** Deterministic fidelity score, triage tier and structural review flags. */
export interface ReviewReport {
  /** Schema version of this report. */
  version: 1;
  /** Integer score from 0 to 100. */
  fidelityScore: number;
  /** Overall triage tier. */
  tier: ReviewTier;
  /** Sorted flags (high, warn, info; then code; then location), capped at `maxFlags`. */
  flags: ReviewFlag[];
  /** Flags dropped by `maxFlags`, counted by code. Empty object when nothing was dropped. */
  omitted: Partial<Record<ReviewFlagCode, number>>;
  /** True when the review scan itself hit `maxReviewXmlBytes`, so flags may be incomplete. */
  scanIncomplete: boolean;
  /** Summary statistics for the input and extraction. */
  stats: {
    /** Input archive size in bytes. */
    inputBytes: number;
    /** Length of extracted text in UTF-16 code units. */
    textChars: number;
    /** Number of XML parts read during extraction. */
    partsRead: number;
    /** Sum of declared uncompressed sizes of image/media entries under package media folders. */
    mediaBytes: number;
  };
}
