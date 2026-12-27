/**
 * CLI handler for `whats-new`: local first-launch notes and dismissible state.
 * Reads CHANGELOG.md from disk and a user-chosen state file. Zero network calls.
 *
 * @packageDocumentation
 */

import { changelogDeltaHasNotes, computeChangelogDelta } from "./changelogDelta.js";
import { formatChangelogDelta } from "./changelogFormat.js";
import { readLocalChangelogMarkdown } from "./changelogLoad.js";
import { userPathProblem } from "./safeStatePath.js";
import {
  markVersionSeen,
  readLastSeenVersion,
  shouldShowWhatsNew,
} from "./whatsNewState.js";

/** Where the command writes. */
export interface WhatsNewIo {
  /** Write to standard output. */
  readonly out: (text: string) => void;
  /** Write to standard error. */
  readonly err: (text: string) => void;
}

/** Lookup data for the packaged changelog. */
export interface WhatsNewLookup {
  /** Path of the running CLI script. */
  readonly scriptPath?: string;
  /** Working directory. */
  readonly cwd?: string;
  /** Injected changelog markdown for tests. */
  readonly changelogMarkdown?: string;
}

const BOOLEAN_FLAGS = new Set(["--json", "--dismiss", "-h", "--help"]);

interface WhatsNewFlags {
  readonly json: boolean;
  readonly dismiss: boolean;
  readonly help: boolean;
  readonly statePath?: string;
  readonly error?: string;
}

/**
 * Help for the `whats-new` command.
 *
 * @param command - How the tool is run.
 */
export function whatsNewUsage(command: string): string {
  return (
    "Usage: " + command + " whats-new --state <file> [--dismiss] [--json]\n\n" +
    "Prints local release notes since the last dismissed version.\n" +
    "Nothing is fetched. Nothing runs on startup.\n\n" +
    "  --state <file>  User-chosen state file that stores the last seen version.\n" +
    "  --dismiss       Record the current version as seen.\n" +
    "  --json          Print machine-readable JSON.\n" +
    "  -h, --help      Show this help.\n\n" +
    "Exit codes: 0 done, 2 wrong usage or a refused state path.\n"
  );
}

/**
 * Handle `whats-new --state <file> [--dismiss] [--json]`.
 *
 * @param args - Arguments after `whats-new`.
 * @param io - Output.
 * @param version - Installed version.
 * @param lookup - Changelog lookup and command name.
 */
export function handleWhatsNewCommand(
  args: readonly string[],
  io: WhatsNewIo,
  version: string,
  lookup: WhatsNewLookup & { readonly command?: string } = {},
): number {
  const command = lookup.command ?? "sovereign-ooxml-text-extract";
  const flags = parseWhatsNewFlags(args);
  if (flags.error !== undefined) return usageError(io, flags.error, command);
  if (flags.help) {
    io.out(whatsNewUsage(command));
    return 0;
  }
  if (flags.statePath === undefined) return usageError(io, "whats-new needs --state <file>.", command);
  const pathError = userPathProblem(flags.statePath);
  if (pathError !== null) return usageError(io, pathError, command);
  return flags.dismiss ? dismissWhatsNew(flags, io, version) : emitWhatsNew(flags, io, version, lookup);
}

function usageError(io: WhatsNewIo, message: string, command: string): number {
  io.err(message + "\n\n" + whatsNewUsage(command));
  return 2;
}

interface WhatsNewParseState {
  readonly seen: Set<string>;
  statePath?: string;
}

function parseWhatsNewFlags(args: readonly string[]): WhatsNewFlags {
  const state: WhatsNewParseState = { seen: new Set<string>() };
  for (let i = 0; i < args.length; i += 1) {
    const next = consumeWhatsNewArg(state, args, i);
    if (typeof next !== "number") return next;
    i = next;
  }
  return flagsFrom(state.seen, state.statePath);
}

function consumeWhatsNewArg(state: WhatsNewParseState, args: readonly string[], index: number): number | WhatsNewFlags {
  // index is in range for the caller loop, so args[index] is a string.
  const arg = args[index] as string;
  if (arg === "--state") return consumeStateFlag(state, args, index);
  if (!BOOLEAN_FLAGS.has(arg)) return flagError("Unknown option for whats-new: " + arg);
  state.seen.add(arg);
  return index;
}

function consumeStateFlag(state: WhatsNewParseState, args: readonly string[], index: number): number | WhatsNewFlags {
  const value = args[index + 1];
  if (value === undefined || value.startsWith("-")) return flagError("Missing value for --state.");
  state.statePath = value;
  return index + 1;
}

function flagError(error: string): WhatsNewFlags {
  return { json: false, dismiss: false, help: false, error };
}

function flagsFrom(seen: Set<string>, statePath: string | undefined): WhatsNewFlags {
  return {
    json: seen.has("--json"),
    dismiss: seen.has("--dismiss"),
    help: seen.has("--help") || seen.has("-h"),
    ...(statePath !== undefined ? { statePath } : {}),
  };
}

function dismissWhatsNew(flags: WhatsNewFlags, io: WhatsNewIo, version: string): number {
  // handleWhatsNewCommand returns early when --state is missing.
  const statePath = flags.statePath as string;
  if (!markVersionSeen(statePath, version)) {
    io.err("Could not persist What's New dismiss state.\n");
    return 2;
  }
  if (flags.json) {
    io.out(JSON.stringify({ dismissed: true, version, statePath }, null, 2) + "\n");
    return 0;
  }
  io.out("What's New dismissed for " + version + ".\n");
  return 0;
}

function emitWhatsNew(flags: WhatsNewFlags, io: WhatsNewIo, version: string, lookup: WhatsNewLookup): number {
  const markdown = lookup.changelogMarkdown ?? readLocalChangelogMarkdown(lookup) ?? "";
  // handleWhatsNewCommand returns early when --state is missing.
  const statePath = flags.statePath as string;
  const show = shouldShowWhatsNew(statePath, version);
  const fromVersion = readLastSeenVersion(statePath) ?? "0.0.0";
  const delta = computeChangelogDelta(markdown, fromVersion, version);
  writeWhatsNewOutput(flags, io, { delta, show, version });
  return 0;
}

function writeWhatsNewOutput(
  flags: WhatsNewFlags,
  io: WhatsNewIo,
  view: { readonly delta: ReturnType<typeof computeChangelogDelta>; readonly show: boolean; readonly version: string },
): void {
  if (flags.json) {
    io.out(JSON.stringify({ show: view.show, version: view.version, delta: view.delta }, null, 2) + "\n");
    return;
  }
  if (!view.show) {
    io.out("No unseen release notes.\n");
    return;
  }
  if (!changelogDeltaHasNotes(view.delta)) {
    io.out("What's New (" + view.version + ")\n\nNo documented changes in this range.\n");
    return;
  }
  io.out(formatChangelogDelta(view.delta));
}
