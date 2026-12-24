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
export type {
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

export {
  applyUpdate,
  classifyInstallPath,
  defaultCommandRunner,
  detectInstallMode,
  detectLocalPackageManager,
  isGlobalInstall,
  spawnTarget,
  upgradeCommandFor,
} from "./selfUpdate.js";
export type {
  ApplyUpdateOptions,
  CommandRunner,
  InstallDetectInput,
  InstallMode,
  PackageManager,
  UpdateOutcome,
} from "./selfUpdate.js";
export {
  BUILD_AGE_HINT_DAYS,
  buildAgeDays,
  buildAgeHintLine,
  isAgeHintSuppressed,
  parseIsoDateUtc,
  TOOL_RELEASE_DATE,
} from "./updateNotice.js";
export type { BuildAgeHintInput } from "./updateNotice.js";
