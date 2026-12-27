/**
 * Local first-launch What's New state. Reads and writes a caller-supplied
 * state file only. Never phones home and refuses vault, secret, symlink,
 * and file-as-parent paths.
 *
 * @packageDocumentation
 */

import { mkdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import * as path from "node:path";
import { compareVersionStrings, normalizeVersion } from "./semver.js";
import { userPathProblem } from "./safeStatePath.js";

/** On-disk What's New state. */
export interface WhatsNewStateFile {
  /** Last version the user dismissed. */
  readonly lastSeenVersion: string;
}

const MAX_STATE_BYTES = 4096;

/**
 * Read the last seen version from a local state file.
 * Missing, unreadable, malformed, or refused paths return null.
 *
 * @param statePath - User-chosen state file path.
 */
export function readLastSeenVersion(statePath: unknown): string | null {
  if (userPathProblem(statePath) !== null) return null;
  const raw = readStateFile(String(statePath));
  return raw === null ? null : parseLastSeenVersion(raw);
}

/**
 * Persist `version` as seen. Returns false when the path is unsafe or the write fails.
 *
 * @param statePath - User-chosen state file path.
 * @param version - Installed version to record.
 */
export function markVersionSeen(statePath: unknown, version: unknown): boolean {
  if (userPathProblem(statePath) !== null) return false;
  const normalized = normalizeVersion(version);
  if (normalized === null) return false;
  return writeStateFile(path.resolve(String(statePath)), normalized);
}

/**
 * Return true when a dismissible What's New report should be shown.
 * First launch (no last-seen version) returns true.
 *
 * @param statePath - User-chosen state file path.
 * @param currentVersion - Installed version.
 */
export function shouldShowWhatsNew(statePath: unknown, currentVersion: unknown): boolean {
  const current = normalizeVersion(currentVersion);
  if (current === null) return false;
  const lastSeen = readLastSeenVersion(statePath);
  if (lastSeen === null) return true;
  return compareVersionStrings(current, lastSeen) > 0;
}

function readStateFile(resolved: string): string | null {
  try {
    const text = readFileSync(resolved, "utf8");
    return text.length > MAX_STATE_BYTES ? null : text;
  } catch {
    // intentional-fallback: missing or unreadable state is treated as unseen.
    return null;
  }
}

function parseLastSeenVersion(raw: string): string | null {
  try {
    const parsed = JSON.parse(raw) as WhatsNewStateFile;
    return normalizeVersion(parsed.lastSeenVersion);
  } catch {
    // intentional-fallback: malformed state is treated as unseen.
    return null;
  }
}

function writeStateFile(resolved: string, version: string): boolean {
  const payload = JSON.stringify({ lastSeenVersion: version }, null, 2) + "\n";
  const dir = path.dirname(resolved);
  const tmp = path.join(dir, "." + path.basename(resolved) + ".tmp");
  try {
    mkdirSync(dir, { recursive: true });
    writeFileSync(tmp, payload, { encoding: "utf8", mode: 0o600 });
    renameSync(tmp, resolved);
    return true;
  } catch {
    // intentional-fallback: a failed local write leaves the previous state intact.
    return false;
  }
}
