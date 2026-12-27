/**
 * Semantic version parsing and comparison used by changelog deltas and the
 * opt-in `update` command. Pure: no I/O.
 *
 * @packageDocumentation
 */

/** Longest version string accepted, so a hostile value cannot make parsing expensive. */
const MAX_VERSION_LENGTH = 256;

/** A parsed semantic version. Core numbers stay strings so very large numbers compare exactly. */
export interface SemVer {
  /** Major number, as digits. */
  readonly major: string;
  /** Minor number, as digits. */
  readonly minor: string;
  /** Patch number, as digits. */
  readonly patch: string;
  /** Prerelease identifiers, empty for a stable version. */
  readonly pre: readonly string[];
}

const CORE_NUMBER = /^(?:0|[1-9][0-9]*)$/;
const IDENTIFIER = /^[0-9A-Za-z-]+$/;

/** The three core numbers, or undefined when the core is not three plain numbers. */
function parseCore(core: string): readonly [string, string, string] | undefined {
  const parts = core.split(".");
  const [major, minor, patch] = parts;
  if (parts.length !== 3 || major === undefined || minor === undefined || patch === undefined) return undefined;
  return parts.every((part) => CORE_NUMBER.test(part)) ? [major, minor, patch] : undefined;
}

/** Dot-separated identifiers; numeric prerelease identifiers may not have leading zeros. */
function validIdentifiers(text: string, prerelease: boolean): boolean {
  return text.split(".").every((id) => {
    if (!IDENTIFIER.test(id)) return false;
    const numeric = /^[0-9]+$/.test(id);
    return !(prerelease && numeric && id.length > 1 && id.startsWith("0"));
  });
}

/** The version without its build metadata, or undefined when that metadata is malformed. */
function stripBuild(text: string): string | undefined {
  const plus = text.indexOf("+");
  if (plus === -1) return text;
  return validIdentifiers(text.slice(plus + 1), false) ? text.slice(0, plus) : undefined;
}

function splitPrerelease(text: string): { core: string; pre: readonly string[] } | undefined {
  const dash = text.indexOf("-");
  if (dash === -1) return { core: text, pre: [] };
  const preText = text.slice(dash + 1);
  return validIdentifiers(preText, true) ? { core: text.slice(0, dash), pre: preText.split(".") } : undefined;
}

/**
 * Parse a semantic version (semver.org 2.0.0), or return undefined when it is not one.
 *
 * @param text - Version string, for example `1.2.3` or `1.2.3-rc.1+build`.
 */
export function parseSemVer(text: string): SemVer | undefined {
  if (text.length === 0 || text.length > MAX_VERSION_LENGTH) return undefined;
  const withoutBuild = stripBuild(text);
  const split = withoutBuild === undefined ? undefined : splitPrerelease(withoutBuild);
  const parsedCore = split === undefined ? undefined : parseCore(split.core);
  if (split === undefined || parsedCore === undefined) return undefined;
  return { major: parsedCore[0], minor: parsedCore[1], patch: parsedCore[2], pre: split.pre };
}

/** Compare two strings of digits by numeric value. */
function compareDigits(a: string, b: string): number {
  if (a.length !== b.length) return a.length < b.length ? -1 : 1;
  if (a === b) return 0;
  return a < b ? -1 : 1;
}

function comparePreIdentifier(a: string, b: string): number {
  const aNumeric = /^[0-9]+$/.test(a);
  const bNumeric = /^[0-9]+$/.test(b);
  if (aNumeric && bNumeric) return compareDigits(a, b);
  if (aNumeric !== bNumeric) return aNumeric ? -1 : 1;
  if (a === b) return 0;
  return a < b ? -1 : 1;
}

function compareEmptyPre(aLen: number, bLen: number): number | undefined {
  if (aLen !== 0 && bLen !== 0) return undefined;
  if (aLen === bLen) return 0;
  return aLen === 0 ? 1 : -1;
}

function comparePre(a: readonly string[], b: readonly string[]): number {
  const emptyOrder = compareEmptyPre(a.length, b.length);
  if (emptyOrder !== undefined) return emptyOrder;
  const limit = Math.min(a.length, b.length);
  for (let i = 0; i < limit; i += 1) {
    const order = comparePreIdentifier(String(a[i]), String(b[i]));
    if (order !== 0) return order;
  }
  return Math.sign(a.length - b.length);
}

/**
 * Compare two parsed versions by precedence. Build metadata is ignored, as the semver rules require.
 *
 * @returns Negative when `a` is older, 0 when equal, positive when `a` is newer.
 */
export function compareSemVer(a: SemVer, b: SemVer): number {
  const major = compareDigits(a.major, b.major);
  if (major !== 0) return major;
  const minor = compareDigits(a.minor, b.minor);
  if (minor !== 0) return minor;
  const patch = compareDigits(a.patch, b.patch);
  if (patch !== 0) return patch;
  return comparePre(a.pre, b.pre);
}

/**
 * Compare two version strings. Returns 0 when either is not a semantic version.
 *
 * @param left - First version.
 * @param right - Second version.
 */
export function compareVersionStrings(left: string, right: string): number {
  const a = parseSemVer(left);
  const b = parseSemVer(right);
  return a === undefined || b === undefined ? 0 : compareSemVer(a, b);
}

/**
 * Normalize a version or tag to `major.minor.patch` with an optional prerelease.
 *
 * @param raw - Candidate version.
 * @returns The normalized version, or null when it is not semver-shaped.
 */
export function normalizeVersion(raw: unknown): string | null {
  if (typeof raw !== "string") return null;
  const trimmed = raw.trim().replace(/^v/i, "");
  if (parseSemVer(trimmed) === undefined) return null;
  const plus = trimmed.indexOf("+");
  return plus === -1 ? trimmed : trimmed.slice(0, plus);
}
