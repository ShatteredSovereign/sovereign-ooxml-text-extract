/**
 * Load a local CHANGELOG.md or a user-specified changelog or release manifest.
 * Zero network calls. Refuses vault, secret, and symlink paths.
 *
 * @packageDocumentation
 */

import { readFileSync, statSync } from "node:fs";
import * as path from "node:path";
import { userPathProblem } from "./safeStatePath.js";

const MAX_CHANGELOG_BYTES = 1_048_576;
const MAX_ROOT_WALK = 6;

/** Loaded changelog markdown or a JSON release list. */
export type ChangelogSource = string | readonly unknown[];

/** Where to look for the packaged CHANGELOG.md. */
export interface ChangelogLookup {
  /** Path of the running CLI script. */
  readonly scriptPath?: string;
  /** Working directory. */
  readonly cwd?: string;
}

/**
 * Read CHANGELOG.md from the running package root, then the working directory.
 * Returns null when no readable changelog is found. Never throws.
 *
 * @param lookup - Script path and working directory.
 */
export function readLocalChangelogMarkdown(lookup: ChangelogLookup): string | null {
  for (const root of candidateChangelogRoots(lookup)) {
    const text = readChangelogFile(path.join(root, "CHANGELOG.md"));
    if (text !== null) return text;
  }
  return null;
}

/**
 * Load a user-specified changelog markdown file or JSON release manifest.
 *
 * @param filePath - User-chosen path.
 */
export function loadUserChangelogSource(filePath: string): ChangelogSource {
  const problem = userPathProblem(filePath);
  if (problem !== null) throw new Error(problem);
  const raw = readBoundedFile(filePath);
  if (looksLikeJson(filePath, raw)) return asReleaseArray(parseJson(raw));
  return raw;
}

function looksLikeJson(filePath: string, raw: string): boolean {
  if (filePath.toLowerCase().endsWith(".json")) return true;
  const trimmed = raw.trim();
  return trimmed.startsWith("[") || trimmed.startsWith("{");
}

function parseJson(raw: string): unknown {
  try {
    return JSON.parse(raw) as unknown;
  } catch {
    throw new Error("Release manifest is not valid JSON.");
  }
}

function asReleaseArray(parsed: unknown): readonly unknown[] {
  if (Array.isArray(parsed)) return parsed;
  const releases = releasesField(parsed);
  if (releases !== null) return releases;
  throw new Error("Release manifest must be a JSON array or an object with a releases array.");
}

function releasesField(parsed: unknown): readonly unknown[] | null {
  if (typeof parsed !== "object" || parsed === null) return null;
  const releases = (parsed as { releases?: unknown }).releases;
  return Array.isArray(releases) ? releases : null;
}

function candidateChangelogRoots(lookup: ChangelogLookup): string[] {
  const roots: string[] = [];
  const packageRoot = findPackageRoot(lookup.scriptPath);
  if (packageRoot !== null) roots.push(packageRoot);
  const cwd = lookup.cwd ?? "";
  if (cwd.trim() !== "" && !roots.includes(path.resolve(cwd))) roots.push(path.resolve(cwd));
  return roots;
}

function findPackageRoot(scriptPath: string | undefined): string | null {
  if (scriptPath === undefined || scriptPath.trim() === "") return null;
  let dir = path.dirname(path.resolve(scriptPath));
  for (let i = 0; i < MAX_ROOT_WALK; i += 1) {
    if (packageJsonExists(dir)) return dir;
    const parent = path.dirname(dir);
    if (parent === dir) return null;
    dir = parent;
  }
  return null;
}

function packageJsonExists(dir: string): boolean {
  try {
    return statSync(path.join(dir, "package.json")).isFile();
  } catch {
    // intentional-fallback: a missing package.json means this directory is not the package root.
    return false;
  }
}

function readChangelogFile(changelogAbs: string): string | null {
  try {
    return readBoundedFile(changelogAbs);
  } catch {
    // intentional-fallback: a missing changelog simply omits release notes.
    return null;
  }
}

function readBoundedFile(changelogAbs: string): string {
  const stat = statSync(changelogAbs);
  if (!stat.isFile()) throw new Error("Changelog file is missing or too large.");
  const text = readFileSync(changelogAbs, "utf8");
  if (text.length > MAX_CHANGELOG_BYTES) throw new Error("Changelog file is missing or too large.");
  return text;
}
