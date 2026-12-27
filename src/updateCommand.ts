/**
 * CLI handler for the opt-in `update` command. The npm registry is queried
 * only because the user ran `update`. Local and npx installs are never modified.
 *
 * @packageDocumentation
 */

import {
  CHECK_UPDATE_FAILED,
  CHECK_UPDATE_OK,
  checkForUpdate,
  formatCheckUpdate,
} from "./registryCheck.js";
import type { CheckUpdateIo, CheckUpdateOptions, CheckUpdateResult, PackageInfo } from "./registryCheck.js";
import { applyUpdate, detectInstallMode, detectLocalPackageManager } from "./selfUpdate.js";
import type { CommandRunner, InstallMode, UpdateOutcome } from "./selfUpdate.js";

/** Options for {@link handleUpdateCommand}. */
export interface UpdateCommandOptions extends CheckUpdateOptions {
  /** How the tool is run, for help text. Defaults to the package name. */
  readonly command?: string;
  /** Resolved path of the running CLI script, for install-mode detection. */
  readonly scriptPath?: string;
  /** Environment variables for install-mode detection. */
  readonly env?: Readonly<Record<string, string | undefined>>;
  /** Injectable process runner for global self-update. */
  readonly commandRunner?: CommandRunner;
}

const ALLOWED_FLAGS = new Set(["--json", "--dry-run", "--quiet", "-h", "--help"]);
const CHECK_UPDATE_USAGE = 2;

interface UpdateFlags {
  readonly help: boolean;
  readonly json: boolean;
  readonly dryRun: boolean;
  readonly error?: string;
}

function parseUpdateFlags(args: readonly string[]): UpdateFlags {
  const flags = new Set(args);
  const unknown = args.find((arg) => !ALLOWED_FLAGS.has(arg));
  if (unknown !== undefined) {
    return { help: false, json: false, dryRun: false, error: "Unknown option for update: " + unknown };
  }
  return {
    help: flags.has("-h") || flags.has("--help"),
    json: flags.has("--json"),
    dryRun: flags.has("--dry-run"),
  };
}

function updateUsage(command: string, pkgName: string): string {
  return (
    "Usage: " + command + " update [--dry-run] [--json]\n\n" +
    "Asks the npm registry once whether a newer version of " + pkgName + " is published,\n" +
    "then upgrades a global install only when you run this command.\n" +
    "Local node_modules, npx caches, and source checkouts are never modified.\n\n" +
    "  --dry-run     Show the upgrade command that would run without modifying anything.\n" +
    "  --json        Print machine-readable JSON.\n" +
    "  -h, --help    Show this help.\n"
  );
}

function detectMode(options: UpdateCommandOptions): { readonly mode: InstallMode; readonly scriptPath: string | undefined } {
  const scriptPath = options.scriptPath ?? process.argv[1];
  return { mode: detectInstallMode({ scriptPath, env: options.env ?? {} }), scriptPath };
}

function describeOutcome(result: CheckUpdateResult, outcome: UpdateOutcome): string {
  const head = "Update available: " + result.currentVersion + " -> " + String(result.latestVersion) + " (install: " + outcome.installMode + ")";
  if (outcome.applied) return head + "\nUpdated with: " + outcome.upgradeCommand + "\n";
  if (outcome.dryRun) return head + "\nDry run: would run: " + outcome.upgradeCommand + "\n";
  return head + "\nThis install is not modified automatically. To upgrade, run:\n  " + outcome.upgradeCommand + "\n";
}

interface ApplyContext {
  readonly pkg: PackageInfo;
  readonly io: CheckUpdateIo;
  readonly options: UpdateCommandOptions;
}

function finishApply(result: CheckUpdateResult, flags: UpdateFlags, ctx: ApplyContext): number {
  const { pkg, io, options } = ctx;
  const { mode, scriptPath } = detectMode(options);
  const outcome = applyUpdate({
    packageName: pkg.name,
    installMode: mode,
    localManager: detectLocalPackageManager(scriptPath),
    dryRun: flags.dryRun,
    ...(options.commandRunner !== undefined ? { runner: options.commandRunner } : {}),
  });
  if (flags.json) {
    io.out(JSON.stringify({ ...result, update: outcome }, null, 2) + "\n");
    return outcome.error === undefined ? CHECK_UPDATE_OK : 1;
  }
  if (outcome.error !== undefined) {
    io.err("Update failed: " + outcome.error + "\nRun manually: " + outcome.upgradeCommand + "\n");
    return 1;
  }
  io.out(describeOutcome(result, outcome));
  return CHECK_UPDATE_OK;
}

function reportNoChange(result: CheckUpdateResult, flags: UpdateFlags, io: CheckUpdateIo): number {
  if (flags.json) {
    io.out(JSON.stringify(result, null, 2) + "\n");
  } else {
    const formatted = formatCheckUpdate(result);
    (formatted.isError ? io.err : io.out)(formatted.text);
  }
  return result.status === "error" ? CHECK_UPDATE_FAILED : CHECK_UPDATE_OK;
}

/** Context for {@link handleUpdateCommand}. */
export interface UpdateCommandContext {
  /** Package name and version. */
  readonly pkg: PackageInfo;
  /** Output. */
  readonly io: CheckUpdateIo;
  /** Replaceable HTTP client, install detection, and runner. */
  readonly options?: UpdateCommandOptions;
}

/**
 * Handle `update [--dry-run] [--json]`.
 * Queries npm only because the user explicitly ran this command.
 *
 * @param args - Arguments after `update`.
 * @param ctx - Package, output, and replaceable collaborators.
 */
export async function handleUpdateCommand(args: readonly string[], ctx: UpdateCommandContext): Promise<number> {
  const { pkg, io } = ctx;
  const options = ctx.options ?? {};
  const flags = parseUpdateFlags(args);
  if (flags.error !== undefined) {
    io.err(flags.error + "\n\n" + updateUsage(options.command ?? pkg.name, pkg.name));
    return CHECK_UPDATE_USAGE;
  }
  if (flags.help) {
    io.out(updateUsage(options.command ?? pkg.name, pkg.name));
    return CHECK_UPDATE_OK;
  }
  const result = await checkForUpdate(pkg, options);
  const canApply = result.status === "update-available" && result.updateAvailable;
  return canApply ? finishApply(result, flags, { pkg, io, options }) : reportNoChange(result, flags, io);
}
