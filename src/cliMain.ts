/**
 * Command dispatch for the package's executable: extract, feedback, check-update,
 * update, whats-new, help and version.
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
import { runCheckUpdate } from "./checkUpdate.js";
import { handleWhatsNewCommand } from "./whatsNewCli.js";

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
    "  " + run + " check-update [--json]      Compare this version with local CHANGELOG.md (offline).\n" +
    "  " + run + " whats-new --state <file>   Show dismissible first-launch release notes.\n" +
    "  " + run + " update [--dry-run] [--json]  Upgrade a global install (or print the exact command).\n" +
    "  " + run + " --version                  Show the version.\n" +
    "  " + run + " help                       Show this help.\n" +
    "In code, see the README.\n"
  );
}

/** Optional collaborators for {@link cliMain}. */
export interface CliMainOptions {
  /** Feedback process hooks. */
  readonly proc?: FeedbackProcess;
  /** HTTP client and install detection for `update`. */
  readonly update?: UpdateCommandOptions;
  /** Terminal and CI facts for the help links. */
  readonly terminal?: TerminalProbe;
  /** Working directory used to find CHANGELOG.md. */
  readonly cwd?: string;
  /** Injected changelog markdown for tests. */
  readonly changelogMarkdown?: string;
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

function unknownLead(command: string): string {
  return command.startsWith("-") ? "Unknown option: " : "Unknown command: ";
}

function handleUnknownOrHelp(argv: readonly string[], pkg: CliPackage, io: ExtractIo, terminal: TerminalProbe): number {
  const command = argv[0];
  const extra = extraMetaArgument(argv);
  if ((isHelpToken(command) || isVersionToken(command)) && extra !== undefined && command !== undefined) {
    return rejectExtraMeta(extra, pkg, io);
  }
  if (isVersionToken(command)) {
    io.out(pkg.version + "\n");
    return 0;
  }
  if (isHelpToken(command)) {
    io.out(withStarLinks(mainUsage(pkg), argv, terminal));
    return 0;
  }
  // undefined and help tokens already returned above, so command is a string.
  const unknown = command as string;
  io.err(unknownLead(unknown) + sanitize(unknown) + "\n\n" + mainUsage(pkg));
  return 2;
}

interface Dispatch {
  readonly argv: readonly string[];
  readonly pkg: CliPackage;
  readonly io: ExtractIo;
  readonly options: CliMainOptions;
  readonly terminal: TerminalProbe;
}

function dispatchKnown(command: string, rest: readonly string[], ctx: Dispatch): number | Promise<number> | undefined {
  const run = "npx " + ctx.pkg.name;
  if (command === "feedback") return feedbackMain(rest, { pkg: ctx.pkg, command: run }, ctx.options.proc ?? realProcess());
  if (command === "update") {
    return handleUpdateCommand(rest, { pkg: ctx.pkg, io: ctx.io, options: { ...ctx.options.update, command: run } });
  }
  if (command === "check-update") {
    return runCheckUpdate(rest, ctx.pkg, ctx.io, checkOptions(ctx, run));
  }
  if (command === "whats-new") {
    return handleWhatsNewCommand(rest, ctx.io, ctx.pkg.version, whatsNewLookup(ctx, run));
  }
  if (command === "extract") {
    return runExtract(rest, ctx.io, {
      version: ctx.pkg.version,
      command: run,
      helpText: () => withStarLinks(extractUsage(run), ctx.argv, ctx.terminal),
    });
  }
  return undefined;
}

function checkOptions(ctx: Dispatch, run: string): {
  command: string;
  scriptPath?: string;
  cwd?: string;
  changelogMarkdown?: string;
} {
  return {
    command: run,
    ...(ctx.options.update?.scriptPath !== undefined ? { scriptPath: ctx.options.update.scriptPath } : {}),
    ...(ctx.options.cwd !== undefined ? { cwd: ctx.options.cwd } : {}),
    ...(ctx.options.changelogMarkdown !== undefined ? { changelogMarkdown: ctx.options.changelogMarkdown } : {}),
  };
}

function whatsNewLookup(ctx: Dispatch, run: string): {
  command: string;
  scriptPath?: string;
  cwd?: string;
  changelogMarkdown?: string;
} {
  return checkOptions(ctx, run);
}

/** Run the command-line interface and return its exit code. */
export async function cliMain(
  argv: readonly string[],
  pkg: CliPackage,
  io: ExtractIo,
  options: CliMainOptions = {},
): Promise<number> {
  const terminal = options.terminal ?? processTerminalFacts;
  const [command, ...rest] = argv;
  if (command !== undefined) {
    const handled = dispatchKnown(command, rest, { argv, pkg, io, options, terminal });
    if (handled !== undefined) return await handled;
  }
  return handleUnknownOrHelp(argv, pkg, io, terminal);
}
