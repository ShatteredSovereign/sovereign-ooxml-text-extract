/**
 * The "extract" command: read one Office file with a size bound, extract its text, and print it.
 *
 * @packageDocumentation
 */

import { closeSync, fstatSync, openSync, readSync } from "node:fs";
import { homedir } from "node:os";
import { extractOoxml } from "./extract.js";
import { withPdfHint } from "./crossHint.js";
import { extractUsage, MAX_INPUT_BYTES, parseExtractArgs } from "./cliArgs.js";
import type { FailOnReviewTier } from "./cliArgs.js";
import type { ReviewFlag, ReviewReport } from "./reviewTypes.js";
import type { Extraction } from "./types.js";

/** Exit code when the command finished. */
export const EXTRACT_OK = 0;
/** Exit code when the file could not be read, or holds no readable document. */
export const EXTRACT_FAILED = 1;
/** Exit code for wrong usage. */
export const EXTRACT_USAGE_ERROR = 2;
/** Exit code when `--fail-on-review` matched the extraction's review tier. */
export const EXTRACT_REVIEW_FAILED = 3;

/** Where the command writes. */
export interface ExtractIo {
  /** Write to standard output. */
  readonly out: (text: string) => void;
  /** Write to standard error. */
  readonly err: (text: string) => void;
}

/** Why a file could not be read. */
export type ReadProblem = "missing" | "not-a-file" | "too-large" | "denied" | "unreadable";

const PROBLEMS: Readonly<Record<ReadProblem, string>> = {
  missing: "no such file",
  "not-a-file": "not a regular file",
  "too-large": "larger than " + String(MAX_INPUT_BYTES / (1024 * 1024)) + " MiB",
  denied: "permission denied",
  unreadable: "could not be read",
};

/** The file-system calls {@link readBounded} makes; tests replace one to simulate a failure. */
export interface FileOps {
  /** Open a file for reading. */
  readonly open: (path: string) => number;
  /** Describe an open file. */
  readonly stat: (fd: number) => { isFile: () => boolean; size: number };
  /** Read from an open file into a buffer. */
  readonly read: (fd: number, buffer: Buffer, offset: number, length: number) => number;
  /** Close an open file. */
  readonly close: (fd: number) => void;
}

const NODE_FILES: FileOps = {
  open: (path) => openSync(path, "r"),
  stat: (fd) => fstatSync(fd),
  read: (fd, buffer, offset, length) => readSync(fd, buffer, offset, length, null),
  close: (fd) => {
    closeSync(fd);
  },
};

/** A file's bytes, or why they could not be read. */
export type FileRead = { readonly bytes: Buffer } | { readonly problem: ReadProblem };

/**
 * Classify a file-system error by its code, without repeating the system's message.
 *
 * @param error - What the file system threw.
 */
export function problemOf(error: unknown): ReadProblem {
  const code = error instanceof Error ? (error as NodeJS.ErrnoException).code : undefined;
  if (code === "ENOENT" || code === "ENOTDIR") return "missing";
  if (code === "EACCES" || code === "EPERM") return "denied";
  if (code === "EISDIR") return "not-a-file";
  return "unreadable";
}

/**
 * Read a regular file of at most limit bytes. The size is checked on the open file before any
 * bytes are read, and reading stops one byte past the limit, so a file that grows meanwhile is
 * still refused rather than loaded whole.
 *
 * @param path - The file to read.
 * @param limit - The most bytes to accept.
 * @param ops - The file-system calls to use.
 */
function readFdBounded(fd: number, limit: number, ops: FileOps): FileRead {
  const stat = ops.stat(fd);
  if (!stat.isFile()) return { problem: "not-a-file" };
  if (stat.size > limit) return { problem: "too-large" };
  const buffer = Buffer.alloc(limit + 1);
  let length = 0;
  while (length < buffer.length) {
    const n = ops.read(fd, buffer, length, buffer.length - length);
    if (n === 0) break;
    length += n;
  }
  return length > limit ? { problem: "too-large" } : { bytes: buffer.subarray(0, length) };
}

/** Read a regular file up to `limit` bytes without following unbounded streams. */
export function readBounded(path: string, limit = MAX_INPUT_BYTES, ops: FileOps = NODE_FILES): FileRead {
  let fd: number;
  try { fd = ops.open(path); } catch (error) { return { problem: problemOf(error) }; }
  try { return readFdBounded(fd, limit, ops); } catch (error) { return { problem: problemOf(error) }; } finally { ops.close(fd); }
}

/** Characters that can rewrite or break a terminal line: controls, DEL, C1 and bidirectional marks. */
// eslint-disable-next-line no-control-regex -- matching control characters is the point
const UNSAFE = /[\u0000-\u001f\u007f-\u009f\u200e\u200f\u2028-\u202e\u2066-\u2069]/g;

/**
 * text safe to put in a one-line message: the home directory becomes ~, control and
 * bidirectional characters are escaped, and long text is cut.
 *
 * @param text - Text that may come from a file name or argument.
 * @param home - The home directory to hide.
 */
export function sanitize(text: string, home = homedir()): string {
  const hidden = home.length > 1 ? text.replaceAll(home, "~") : text;
  const clean = hidden.replace(UNSAFE, (c) => "\\u" + c.charCodeAt(0).toString(16).padStart(4, "0"));
  const MAX_SANITIZE_CHARS = 200;
  return clean.length > MAX_SANITIZE_CHARS ? clean.slice(0, MAX_SANITIZE_CHARS) + "..." : clean;
}

/** Describe an incomplete result on standard error, so a partial extraction is never silent. */
function warnIncomplete(result: Extraction, io: ExtractIo): void {
  if (result.entryLimitReached) io.err("warning: stopped at the limit on the number of parts read\n");
  if (result.directoryIncomplete === true) {
    io.err("warning: the ZIP central directory could not be walked completely\n");
  }
  for (const skipped of result.skippedEntries) {
    io.err("warning: skipped " + sanitize(skipped.name) + ": " + skipped.reason + "\n");
  }
}

/** Format one flag entry for the one-line stderr review summary, sanitizing any sheet name. */
function formatFlagSummary(flag: ReviewFlag): string {
  const base = flag.code + " x" + String(flag.count);
  if (flag.location.format === "xlsx" && flag.location.sheet !== undefined && flag.location.sheet !== "") {
    return base + " [" + sanitize(flag.location.sheet) + "]";
  }
  return base;
}

/** Format the one-line stderr review summary when `--review` is used without `--json`. */
export function formatReviewSummary(review: ReviewReport): string {
  const count = review.flags.length;
  const noun = count === 1 ? "flag" : "flags";
  const head = "review: score " + String(review.fidelityScore) + ", " + review.tier + ", " + String(count) + " " + noun;
  if (count === 0) return head + "\n";
  return head + " (" + review.flags.map(formatFlagSummary).join(", ") + ")\n";
}

/** True when `review.tier` meets or exceeds `threshold`. */
function exceedsReviewThreshold(review: ReviewReport, threshold: FailOnReviewTier): boolean {
  if (threshold === "review_required") return review.tier === "review_required";
  return review.tier === "review_required" || review.tier === "review_recommended";
}

/** Why an empty result means the file held no readable document, or undefined when it is simply empty. */
function failureOf(result: Extraction): string | undefined {
  if (result.emptyReason === "not-a-zip") return "not a .docx, .xlsx or .pptx file (not a ZIP archive)";
  if (result.emptyReason === "encrypted") return "encrypted or a legacy Office file";
  if (result.emptyReason === "no-text-parts") return "no readable text parts for this format";
  return undefined;
}

/**
 * The failure text for standard error. Only a file that is not an Office container at all can be a
 * PDF, so only `not-a-zip` failures can carry the PDF cross-hint.
 */
function failureMessage(failure: string, result: Extraction, file: string, bytes: Uint8Array): string {
  return result.emptyReason === "not-a-zip" ? withPdfHint(failure, file, bytes) : failure;
}

/**
 * The file a "Cannot tell the format from the file name" error is about, or undefined.
 *
 * Only that error qualifies: it is the usage error an unsupported extension such as `.pdf` reaches.
 * Other usage errors (unknown options, bad values) are not about the input file's type.
 */
function unknownFormatFile(argv: readonly string[]): string | undefined {
  const again = parseExtractArgs(argv);
  if (again.kind !== "error" || !again.message.startsWith("Cannot tell the format from the file name.")) return undefined;
  // After `--` every argument is positional, even one that starts with `-`.
  const end = argv.indexOf("--");
  const before = (end === -1 ? argv : argv.slice(0, end)).filter((arg) => !arg.startsWith("-"));
  const positional = end === -1 ? before : [...before, ...argv.slice(end + 1)];
  return positional[0];
}

/**
 * Run the extract command.
 *
 * @param argv - Arguments after the word "extract".
 * @param io - Output.
 * @param version - Package version, for --version.
 * @param command - How the tool is run, for the help text.
 * @param helpText - The help text to print for --help; defaults to the plain usage. cliMain.ts passes
 *   one that adds the Star/Feedback links for a person at a terminal.
 */
/** Runtime metadata for {@link runExtract}. */
export interface RunExtractOptions {
  readonly version: string;
  readonly command: string;
  readonly helpText?: () => string;
}

/** Execute the `extract` CLI subcommand and return its exit code. */
export function runExtract(argv: readonly string[], io: ExtractIo, options: RunExtractOptions): number {
  const { version, command } = options;
  const helpText = options.helpText ?? ((): string => extractUsage(command));
  const request = parseExtractArgs(argv);
  if (request.kind === "help") {
    io.out(helpText());
    return EXTRACT_OK;
  }
  if (request.kind === "version") {
    io.out(version + "\n");
    return EXTRACT_OK;
  }
  if (request.kind === "error") {
    io.err(sanitize(withPdfHint(request.message, unknownFormatFile(argv) ?? "")) + "\n\n" + extractUsage(command));
    return EXTRACT_USAGE_ERROR;
  }
  return executeExtract(request, io);
}

/** Execute a validated extract request and return its process exit code. */
function formatExtractStdout(request: Extract<ReturnType<typeof parseExtractArgs>, { kind: "extract" }>, result: Extraction): string {
  if (request.json) return JSON.stringify(result) + "\n";
  return result.text === "" ? "" : result.text + "\n";
}

function evaluateExtractOutcome(
  request: Extract<ReturnType<typeof parseExtractArgs>, { kind: "extract" }>,
  result: Extraction,
  bytes: Buffer,
  io: ExtractIo,
): number {
  const failure = failureOf(result);
  if (failure !== undefined) {
    io.err("extract: " + sanitize(request.file) + ": " + failureMessage(failure, result, request.file, bytes) + "\n");
    return EXTRACT_FAILED;
  }
  if (request.failOnReview !== undefined && result.review !== undefined && exceedsReviewThreshold(result.review, request.failOnReview)) {
    return EXTRACT_REVIEW_FAILED;
  }
  return EXTRACT_OK;
}

function executeExtract(
  request: Extract<ReturnType<typeof parseExtractArgs>, { kind: "extract" }>,
  io: ExtractIo,
): number {
  const read = readBounded(request.file);
  if ("problem" in read) {
    io.err("extract: " + sanitize(request.file) + ": " + PROBLEMS[read.problem] + "\n");
    return EXTRACT_FAILED;
  }
  const result = extractOoxml(read.bytes, request.format, request.review ? { review: true } : {});
  io.out(formatExtractStdout(request, result));
  warnIncomplete(result, io);
  if (request.review && !request.json && result.review !== undefined) io.err(formatReviewSummary(result.review));
  return evaluateExtractOutcome(request, result, read.bytes, io);
}
