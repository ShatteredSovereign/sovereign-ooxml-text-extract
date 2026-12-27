/**
 * User-initiated offline `check-update`: compare the installed version against
 * local CHANGELOG.md or a caller-specified `--changelog` / `--manifest` file.
 * Never opens a network connection and never runs on startup.
 *
 * @packageDocumentation
 */

import {
  changelogDeltaHasNotes,
  computeChangelogDelta,
  latestDocumentedVersion,
} from "./changelogDelta.js";
import type { ChangelogDelta } from "./changelogDelta.js";
import { formatChangelogDelta } from "./changelogFormat.js";
import { loadUserChangelogSource, readLocalChangelogMarkdown } from "./changelogLoad.js";
import type { ChangelogSource } from "./changelogLoad.js";
import { compareVersionStrings } from "./semver.js";

/** Exit code: the check ran. */
export const CHECK_UPDATE_OK = 0;
/** Exit code: the command line was wrong or the changelog could not be read. */
export const CHECK_UPDATE_USAGE = 2;

/** Where the command writes. */
export interface CheckUpdateIo {
  /** Write to standard output. */
  readonly out: (text: string) => void;
  /** Write to standard error. */
  readonly err: (text: string) => void;
}

/** Package name and installed version. */
export interface PackageInfo {
  /** Package name. */
  readonly name: string;
  /** Installed version. */
  readonly version: string;
}

/** Options for {@link runCheckUpdate}. */
export interface RunCheckUpdateOptions {
  /** How the tool is run, for the help text. */
  readonly command?: string;
  /** Path of the running CLI script. */
  readonly scriptPath?: string;
  /** Working directory. */
  readonly cwd?: string;
  /** Injected changelog markdown for tests. */
  readonly changelogMarkdown?: string;
}

/** Result of a local changelog comparison. */
export interface LocalCheckUpdateResult {
  /** Package name. */
  readonly package: string;
  /** Installed version. */
  readonly currentVersion: string;
  /** Latest version documented in the changelog, or null. */
  readonly latestVersion: string | null;
  /** True when the changelog documents a newer version. */
  readonly updateAvailable: boolean;
  /** What the check found. */
  readonly status: "up-to-date" | "update-available" | "error";
  /** Human-readable summary. */
  readonly message: string;
  /** Aggregated notes from the installed version to the latest documented version. */
  readonly changelogDelta: ChangelogDelta;
}

const BOOLEAN_FLAGS = new Set(["--json", "-h", "--help"]);
const VALUE_FLAGS = new Set(["--changelog", "--manifest"]);

interface CheckFlags {
  readonly json: boolean;
  readonly help: boolean;
  readonly changelogPath?: string;
  readonly manifestPath?: string;
  readonly error?: string;
}

/**
 * Help for the `check-update` command.
 *
 * @param command - How the tool is run.
 * @param name - Package name.
 */
export function checkUpdateUsage(command: string, name: string): string {
  return (
    "Usage: " + command + " check-update [--changelog <file>] [--manifest <file>] [--json]\n\n" +
    "Compares the installed version of " + name + " against local CHANGELOG.md,\n" +
    "or against a file you name with --changelog or --manifest.\n" +
    "This is manual and offline: nothing is fetched, and nothing runs on startup.\n\n" +
    "  --changelog <file>  Read this Keep a Changelog file.\n" +
    "  --manifest <file>   Read this JSON release manifest.\n" +
    "  --json              Print machine-readable JSON.\n" +
    "  -h, --help          Show this help.\n\n" +
    "Exit codes: 0 checked, 2 wrong usage or an unreadable changelog.\n"
  );
}

/**
 * Run the offline `check-update` command.
 *
 * @param argv - Arguments after `check-update`.
 * @param pkg - Package name and installed version.
 * @param io - Output.
 * @param options - Help text, changelog lookup, and injected markdown.
 */
export function runCheckUpdate(
  argv: readonly string[],
  pkg: PackageInfo,
  io: CheckUpdateIo,
  options: RunCheckUpdateOptions = {},
): number {
  const command = options.command ?? pkg.name;
  const flags = parseCheckUpdateArgs(argv);
  if (flags.error !== undefined) return usageError(io, flags.error, command, pkg.name);
  if (flags.help) {
    io.out(checkUpdateUsage(command, pkg.name));
    return CHECK_UPDATE_OK;
  }
  return emitCheck({ flags, pkg, io, options, command });
}

function usageError(io: CheckUpdateIo, message: string, command: string, name: string): number {
  io.err(message + "\n\n" + checkUpdateUsage(command, name));
  return CHECK_UPDATE_USAGE;
}

interface ParseState {
  readonly seen: Set<string>;
  changelogPath?: string;
  manifestPath?: string;
}

function parseCheckUpdateArgs(argv: readonly string[]): CheckFlags {
  const state: ParseState = { seen: new Set<string>() };
  for (let i = 0; i < argv.length; i += 1) {
    const next = consumeCheckArg(state, argv, i);
    if (typeof next !== "number") return next;
    i = next;
  }
  return finishFlags(state.seen, state.changelogPath, state.manifestPath);
}

function consumeCheckArg(state: ParseState, argv: readonly string[], index: number): number | CheckFlags {
  // index is in range for the caller loop, so argv[index] is a string.
  const arg = argv[index] as string;
  if (VALUE_FLAGS.has(arg)) return consumeValueFlag(state, argv, index, arg);
  if (!BOOLEAN_FLAGS.has(arg)) return flagError("check-update does not accept " + JSON.stringify(arg));
  state.seen.add(arg);
  return index;
}

function consumeValueFlag(state: ParseState, argv: readonly string[], index: number, arg: string): number | CheckFlags {
  const taken = takeValue(argv, index, arg);
  if ("error" in taken) return flagError(taken.error);
  if (arg === "--changelog") state.changelogPath = taken.value;
  else state.manifestPath = taken.value;
  return index + 1;
}

function takeValue(argv: readonly string[], index: number, flag: string): { value: string } | { error: string } {
  const value = argv[index + 1];
  if (value === undefined || value.startsWith("-")) return { error: "Missing value for " + flag + "." };
  return { value };
}

function flagError(error: string): CheckFlags {
  return { json: false, help: false, error };
}

function finishFlags(seen: Set<string>, changelogPath: string | undefined, manifestPath: string | undefined): CheckFlags {
  if (changelogPath !== undefined && manifestPath !== undefined) {
    return flagError("Use either --changelog or --manifest, not both.");
  }
  return {
    json: seen.has("--json"),
    help: seen.has("--help") || seen.has("-h"),
    ...(changelogPath !== undefined ? { changelogPath } : {}),
    ...(manifestPath !== undefined ? { manifestPath } : {}),
  };
}

interface EmitContext {
  readonly flags: CheckFlags;
  readonly pkg: PackageInfo;
  readonly io: CheckUpdateIo;
  readonly options: RunCheckUpdateOptions;
  readonly command: string;
}

function emitCheck(ctx: EmitContext): number {
  try {
    const source = resolveSource(ctx.flags, ctx.options);
    return writeResult(compareAgainstChangelog(source, ctx.pkg), ctx.flags, ctx.io);
  } catch (error) {
    return usageError(
      ctx.io,
      "Could not read changelog or release manifest: " + changelogErrorDetail(error),
      ctx.command,
      ctx.pkg.name,
    );
  }
}

/**
 * Describe a changelog read failure without a stack trace.
 *
 * @param error - Thrown value.
 */
export function changelogErrorDetail(error: unknown): string {
  return error instanceof Error ? error.message : "could not read the changelog";
}

function resolveSource(flags: CheckFlags, options: RunCheckUpdateOptions): ChangelogSource {
  if (flags.changelogPath !== undefined) return loadUserChangelogSource(flags.changelogPath);
  if (flags.manifestPath !== undefined) return loadUserChangelogSource(flags.manifestPath);
  if (options.changelogMarkdown !== undefined) return options.changelogMarkdown;
  return readLocalChangelogMarkdown(options) ?? "";
}

/**
 * Compare `pkg.version` against the latest version documented in `source`.
 *
 * @param source - Changelog markdown or JSON release list.
 * @param pkg - Package name and installed version.
 */
export function compareAgainstChangelog(source: ChangelogSource, pkg: PackageInfo): LocalCheckUpdateResult {
  const latestVersion = latestDocumentedVersion(source);
  const delta = computeChangelogDelta(source, pkg.version, latestVersion ?? pkg.version);
  if (latestVersion === null) {
    return localResult(pkg, delta, {
      latestVersion: null,
      updateAvailable: false,
      status: "error",
      message: "Changelog or release manifest did not include a version.",
    });
  }
  const updateAvailable = compareVersionStrings(latestVersion, pkg.version) > 0;
  const message = updateAvailable
    ? "Update available: " + pkg.version + " -> " + latestVersion + "."
    : pkg.name + " " + pkg.version + " is up to date.";
  return localResult(pkg, delta, {
    latestVersion,
    updateAvailable,
    status: updateAvailable ? "update-available" : "up-to-date",
    message,
  });
}

function localResult(
  pkg: PackageInfo,
  changelogDelta: ChangelogDelta,
  fields: Pick<LocalCheckUpdateResult, "latestVersion" | "updateAvailable" | "status" | "message">,
): LocalCheckUpdateResult {
  return {
    package: pkg.name,
    currentVersion: pkg.version,
    changelogDelta,
    ...fields,
  };
}

function writeResult(result: LocalCheckUpdateResult, flags: CheckFlags, io: CheckUpdateIo): number {
  if (flags.json) {
    io.out(JSON.stringify(result, null, 2) + "\n");
    return result.status === "error" ? CHECK_UPDATE_USAGE : CHECK_UPDATE_OK;
  }
  if (result.status === "error") {
    io.err(result.message + "\n");
    return CHECK_UPDATE_USAGE;
  }
  io.out(result.message + "\n");
  if (result.updateAvailable && changelogDeltaHasNotes(result.changelogDelta)) {
    io.out("\n" + formatChangelogDelta(result.changelogDelta));
  }
  return CHECK_UPDATE_OK;
}
