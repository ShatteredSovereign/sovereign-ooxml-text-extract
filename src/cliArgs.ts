/**
 * Argument parsing for the "extract" command. Pure: no I/O.
 *
 * @packageDocumentation
 */

import { parseArgs } from "node:util";
import type { OoxmlFormat } from "./types.js";

/** Largest input file the command reads, in bytes. */
export const MAX_INPUT_BYTES = 256 * 1024 * 1024;

const EXTENSIONS: ReadonlyMap<string, OoxmlFormat> = new Map<string, OoxmlFormat>([
  ["docx", "docx"],
  ["docm", "docx"],
  ["xlsx", "xlsx"],
  ["xlsm", "xlsx"],
  ["pptx", "pptx"],
  ["pptm", "pptx"],
]);

const FORMATS: readonly string[] = ["docx", "xlsx", "pptx"];
const FAIL_TIERS = ["review_required", "review_recommended"] as const;

/** Review tier threshold accepted by `--fail-on-review`. */
export type FailOnReviewTier = (typeof FAIL_TIERS)[number];

/** What the extract command was asked to do. */
export type ExtractRequest =
  | { readonly kind: "help" }
  | { readonly kind: "version" }
  | { readonly kind: "error"; readonly message: string }
  | {
      readonly kind: "extract";
      readonly file: string;
      readonly json: boolean;
      readonly format: OoxmlFormat;
      readonly review: boolean;
      readonly failOnReview?: FailOnReviewTier;
    };

/** Help text for the extract command. */
const BYTES_PER_MIB = 1024 * 1024;

/** Usage text for the `extract` subcommand. */
export function extractUsage(command: string): string {
  return (
    "Usage: " + command + " extract <file> [--json] [--format docx|xlsx|pptx] [--review] [--fail-on-review[=review_required|review_recommended]]\n\n" +
    "Prints the plain text of a .docx, .xlsx or .pptx file (also .docm, .xlsm, .pptm).\n" +
    "The format comes from the file extension unless --format names it.\n\n" +
    "  --json                         Print the full result as JSON: text, truncated, entryLimitReached,\n" +
    "                                 directoryIncomplete, skippedEntries, emptyReason (and review when --review is passed).\n" +
    "  --format <format>              Read the file as this format, whatever its extension.\n" +
    "  --review                       Compute deterministic fidelity score and review flags.\n" +
    "                                 With --json, adds review to JSON; otherwise prints a one-line summary to stderr.\n" +
    "  --fail-on-review[=<tier>]      Implies --review. Exit 3 when tier is review_required (default)\n" +
    "                                 or at least review_recommended.\n" +
    "  -h, --help                     Show this help.\n" +
    "  -v, --version                  Show the version.\n\n" +
    "Exit codes: 0 done, 1 the file could not be read or holds no readable document, 2 wrong usage, 3 review threshold hit.\n" +
    "Files over " + String(MAX_INPUT_BYTES / BYTES_PER_MIB) + " MiB are refused.\n"
  );
}

/** The format named by a file's extension, or undefined. */
function formatFromName(file: string): OoxmlFormat | undefined {
  const base = file.slice(Math.max(file.lastIndexOf("/"), file.lastIndexOf("\\")) + 1);
  const dot = base.lastIndexOf(".");
  return dot <= 0 ? undefined : EXTENSIONS.get(base.slice(dot + 1).toLowerCase());
}

/**
 * Rewrite bare `--fail-on-review` (before `--`) to `--fail-on-review=review_required` so Node's
 * `parseArgs` handles both the bare flag and `--fail-on-review=<tier>` without consuming `<file>`.
 */
function normalizeFailOnReview(argv: readonly string[]): string[] {
  const out: string[] = [];
  let stop = false;
  for (const arg of argv) {
    if (arg === "--") stop = true;
    out.push(!stop && arg === "--fail-on-review" ? "--fail-on-review=review_required" : arg);
  }
  return out;
}

/**
 * Parse the arguments after the word "extract".
 *
 * @param argv - Arguments after "extract".
 */
export function parseExtractArgs(argv: readonly string[]): ExtractRequest {
  let parsed: ReturnType<typeof parseArgs>;
  try {
    parsed = parseArgs({
      args: normalizeFailOnReview(argv),
      options: {
        json: { type: "boolean" },
        format: { type: "string" },
        review: { type: "boolean" },
        "fail-on-review": { type: "string" },
        help: { type: "boolean", short: "h" },
        version: { type: "boolean", short: "v" },
      },
      allowPositionals: true,
      strict: true,
    });
  } catch (error) {
    // parseArgs throws a TypeError for unknown options and missing option values.
    return { kind: "error", message: (error as Error).message };
  }
  const { values, positionals } = parsed;
  if (values["help"] === true) return { kind: "help" };
  if (values["version"] === true) return { kind: "version" };
  if (positionals.length === 0) return { kind: "error", message: "extract needs a file." };
  if (positionals.length > 1) return { kind: "error", message: "extract reads one file at a time." };
  // parseArgs guarantees a positional is a string; the cast only narrows the declared type.
  const file = positionals[0] as string;
  return buildExtractRequest(file, values);
}

/** Validate `--format` and `--fail-on-review` and build the final extract request. */
function resolveExtractFormat(file: string, named: unknown): OoxmlFormat | { error: string } {
  if (named !== undefined && !FORMATS.includes(named as string)) return { error: "--format must be docx, xlsx or pptx." };
  const format = named === undefined ? formatFromName(file) : (named as OoxmlFormat);
  return format === undefined ? { error: "Cannot tell the format from the file name. Use --format docx, xlsx or pptx." } : format;
}

function buildExtractRequest(file: string, values: ReturnType<typeof parseArgs>["values"]): ExtractRequest {
  const format = resolveExtractFormat(file, values["format"]);
  if (typeof format !== "string") return { kind: "error", message: format.error };
  const failRaw = values["fail-on-review"];
  if (failRaw !== undefined && !FAIL_TIERS.includes(failRaw as FailOnReviewTier)) {
    return { kind: "error", message: "--fail-on-review must be review_required or review_recommended." };
  }
  const failOnReview = failRaw as FailOnReviewTier | undefined;
  const review = values["review"] === true || failOnReview !== undefined;
  return failOnReview === undefined
    ? { kind: "extract", file, json: values["json"] === true, format, review }
    : { kind: "extract", file, json: values["json"] === true, format, review, failOnReview };
}
