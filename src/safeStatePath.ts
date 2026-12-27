/**
 * Fail-closed path checks for What's New state and user-specified changelog files.
 * Refuses user symlink paths, vault or secret directories, and file-as-parent
 * paths on POSIX and Windows. OS root symlink ancestors such as macOS `/var`
 * are allowed so a normal temp or home path still works.
 *
 * @packageDocumentation
 */

import { lstatSync } from "node:fs";
import * as path from "node:path";

/** Minimal lstat result used by the path walker. */
export interface PathStat {
  /** True when the path is a symbolic link. */
  isSymbolicLink(): boolean;
  /** True when the path is a regular file. */
  isFile(): boolean;
  /** True when the path is a directory. */
  isDirectory(): boolean;
}

/** Filesystem hooks so tests can inject POSIX or Windows behavior. */
export interface PathFs {
  /** Describe a path without following a final symlink. */
  lstatSync(target: string): PathStat;
}

/** Options for {@link userPathProblem}. */
export interface UserPathOptions {
  /** Platform whose path rules apply. Defaults to `process.platform`. */
  readonly platform?: NodeJS.Platform;
  /** Filesystem hooks. Defaults to `lstatSync`. */
  readonly fs?: PathFs;
}

const MAX_PATH_CHARS = 4096;
const MAX_ANCESTOR_DEPTH = 64;
const VAULT_SEGMENTS = new Set([
  "vault",
  "vaults",
  ".vault",
  "secret",
  "secrets",
  ".secret",
  ".secrets",
]);

const NODE_FS: PathFs = {
  lstatSync: (target) => lstatSync(target),
};

/**
 * Split a path on both POSIX and Windows separators.
 *
 * @param input - Path text.
 */
export function splitPathSegments(input: string): string[] {
  return input.replace(/\\/g, "/").split("/").filter((part) => part.length > 0 && part !== ".");
}

/**
 * True when any path segment is a vault or secret directory name.
 *
 * @param input - Path text.
 */
export function isVaultOrSecretPath(input: string): boolean {
  return splitPathSegments(input).some((segment) => VAULT_SEGMENTS.has(segment.toLowerCase()));
}

/**
 * Return a user-facing error when a path is unsafe, or null when it may be used.
 *
 * @param filePath - User-chosen path.
 * @param options - Platform and filesystem hooks.
 */
export function userPathProblem(filePath: unknown, options: UserPathOptions = {}): string | null {
  if (typeof filePath !== "string" || filePath.trim() === "") return "Path must be a non-empty string.";
  if (filePath.length > MAX_PATH_CHARS) return "Path is too long.";
  if (filePath.includes("\0")) return "Path must not contain NUL bytes.";
  if (isVaultOrSecretPath(filePath)) return "Refusing path under a vault or secret directory.";
  return walkPathProblem(filePath, options.platform ?? process.platform, options.fs ?? NODE_FS);
}

function pathApi(platform: NodeJS.Platform): path.PlatformPath {
  return platform === "win32" ? path.win32 : path.posix;
}

function foldDrive(value: string, platform: NodeJS.Platform): string {
  if (platform !== "win32" || !/^[A-Za-z]:/.test(value)) return value;
  return value.charAt(0).toLowerCase() + value.slice(1);
}

function walkPathProblem(filePath: string, platform: NodeJS.Platform, fs: PathFs): string | null {
  const paths = pathApi(platform);
  const resolved = foldDrive(paths.resolve(filePath), platform);
  if (isVaultOrSecretPath(resolved)) return "Refusing path under a vault or secret directory.";
  return inspectAncestors(resolved, paths, fs);
}

function inspectAncestors(resolved: string, paths: path.PlatformPath, fs: PathFs): string | null {
  const chain = ancestorChain(resolved, paths);
  for (let i = 0; i < chain.length; i += 1) {
    // i is in range for this loop, so chain[i] is a string.
    const current = chain[i] as string;
    const problem = inspectOne(current, i === chain.length - 1, fs, paths);
    if (problem !== null) return problem;
  }
  return null;
}

function ancestorChain(resolved: string, paths: path.PlatformPath): string[] {
  const chain: string[] = [];
  let current = resolved;
  for (let depth = 0; depth < MAX_ANCESTOR_DEPTH; depth += 1) {
    chain.push(current);
    const parent = paths.dirname(current);
    if (parent === current) break;
    current = parent;
  }
  return chain.reverse();
}

function inspectOne(target: string, isLeaf: boolean, fs: PathFs, paths: path.PlatformPath): string | null {
  const stat = lstatOrMissing(target, fs);
  if (stat === "missing") return null;
  if (stat === "notdir") return "Refusing path whose parent is a file.";
  const symlinkIssue = symlinkIssueOf(stat, target, isLeaf, paths);
  if (symlinkIssue !== null) return symlinkIssue;
  if (!isLeaf && stat.isFile()) return "Refusing path whose parent is a file.";
  if (isLeaf && stat.isDirectory()) return "Refusing directory path; expected a file.";
  return null;
}

function symlinkIssueOf(stat: PathStat, target: string, isLeaf: boolean, paths: path.PlatformPath): string | null {
  if (!stat.isSymbolicLink()) return null;
  if (isLeaf || !isRootSymlinkAncestor(target, paths)) return "Refusing symlink path.";
  return null;
}

function isRootSymlinkAncestor(target: string, paths: path.PlatformPath): boolean {
  const parent = paths.dirname(target);
  return parent !== target && paths.dirname(parent) === parent;
}

function lstatOrMissing(target: string, fs: PathFs): PathStat | "missing" | "notdir" {
  try {
    return fs.lstatSync(target);
  } catch (error) {
    return classifyLstatError(error);
  }
}

function classifyLstatError(error: unknown): "missing" | "notdir" {
  const code = error instanceof Error ? (error as NodeJS.ErrnoException).code : undefined;
  if (code === "ENOTDIR") return "notdir";
  return "missing";
}
