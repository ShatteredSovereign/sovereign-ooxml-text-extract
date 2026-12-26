/**
 * Command dispatch for the package's executable: "extract" and "feedback", plus check-update, help and version.
 *
 * @packageDocumentation
 */

import { handleUpdateCommand } from "./updateCommand.js";
import { processTerminalFacts, showStarLinks, STAR_LINKS_HELP, type TerminalFacts } from "./cliStarLinks.js";
import type { UpdateCommandOptions } from "./updateCommand.js";
import { runExtract, sanitize } from "./extractCli.js";
import { extractUsage } from "./cliArgs.js";
import type { ExtractIo } from "./extractCli.js";
import { feedbackMain } from "./feedbackSystem.js";
import { realProcess, type FeedbackProcess } from "./feedbackSystem.js";

/** Package name and version, as read from package.json. */
export interface CliPackage {
  /** Package name. */
  readonly name: string;
  /** Package version. */
  readonly version: string;
}

/**
 * Terminal and CI facts that decide whether interactive help adds the Star/Feedback links.
 * Default: this process (cliStarLinks.ts). Tests pass fixed facts.
 */
export type TerminalProbe = (argv: readonly string[]) => TerminalFacts;

/** `text` followed by the Star/Feedback links only for a person at a terminal. */
function withStarLinks(text: string, argv: readonly string[], terminal: TerminalProbe): string {
  return showStarLinks(terminal(argv)) ? text + STAR_LINKS_HELP + "\n" : text;
}

/** Help shown when no command, or --help, is given. */
export function mainUsage(pkg: CliPackage): string {
  const run = "npx " + pkg.name;
  return (
    pkg.name + " " + pkg.version + " extracts plain text from .docx, .xlsx and .pptx files.\n" +
    "Usage:\n" +
    "  " + run + " extract <file> [--json]    Print the text of a file (run with --help for options).\n" +
    "  " + run + " feedback                   Report a bug or request a feature (run with --help for options).\n" +
    "  " + run + " check-update [--apply] [--dry-run] [--json]  Check npm once (manual only).\n" +
    "  " + run + " update [--dry-run] [--json]  Upgrade a global install (or print the exact command).\n" +
    "  " + run + " --version                  Show the version.\n" +
    "  " + run + " help                       Show this help.\n" +
    "In code, see the README.\n"
  );
}

/**
 * Run the command line.
 *
 * @param argv - Arguments after the program name.
 * @param pkg - Package name and version.
 * @param io - Output for extract, help and version.
 * @param proc - The process the feedback command runs in.
 * @param update - HTTP client and time limit for check-update.
 * @param terminal - Terminal and CI facts for the help links.
 */
/** Optional collaborators for {@link cliMain}. */
export interface CliMainOptions {
  readonly proc?: FeedbackProcess;
  readonly update?: UpdateCommandOptions;
  readonly terminal?: TerminalProbe;
}

function isHelpToken(command: string | undefined): boolean {
  return command === undefined || command === "--help" || command === "-h" || command === "help";
}

function isVersionToken(command: string | undefined): boolean {
  return command === "--version" || command === "-v";
}

function extraMetaArgument(argv: readonly string[]): string | undefined {
  return argv.length > 1 ? argv[1] : undefined;
}

function rejectExtraMeta(extra: string, pkg: CliPackage, io: ExtractIo): number {
  io.err("Unknown option: " + sanitize(extra) + "\n\n" + mainUsage(pkg));
  return 2;
}

function handleUnknownOrHelp(argv: readonly string[], pkg: CliPackage, io: ExtractIo, terminal: TerminalProbe): number {
  const command = argv[0];
  const extra = extraMetaArgument(argv);
  if ((isHelpToken(command) || isVersionToken(command)) && extra !== undefined && command !== undefined) {
    return rejectExtraMeta(extra, pkg, io);
  }
  if (isVersionToken(command)) { io.out(pkg.version + "\n"); return 0; }
  if (isHelpToken(command)) {
    io.out(withStarLinks(mainUsage(pkg), argv, terminal));
    return 0;
  }
  io.err(mainUsage(pkg));
  return 2;
}

/** Run the command-line interface and return its exit code. */
export async function cliMain(
  argv: readonly string[],
  pkg: CliPackage,
  io: ExtractIo,
  options: CliMainOptions = {},
): Promise<number> {
  const proc = options.proc ?? realProcess();
  const update = options.update ?? {};
  const terminal = options.terminal ?? processTerminalFacts;
  const [command, ...rest] = argv;
  const run = "npx " + pkg.name;
  if (command === "feedback") return feedbackMain(rest, { pkg, command: run }, proc);
  if (command === "check-update" || command === "update") return handleUpdateCommand(command, rest, { pkg, io, options: { ...update, command: run } });
  if (command === "extract") return runExtract(rest, io, { version: pkg.version, command: run, helpText: () => withStarLinks(extractUsage(run), argv, terminal) });
  return handleUnknownOrHelp(argv, pkg, io, terminal);
}
