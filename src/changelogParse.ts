/**
 * Keep a Changelog parser for Sovereign Suite release notes.
 * Fail-safe: malformed or empty input yields an empty list and never throws.
 *
 * @packageDocumentation
 */

import { compareVersionStrings, normalizeVersion } from "./semver.js";

/** Grouped changelog buckets used by the What's New aggregator. */
export type ChangelogGroup = "features" | "bugFixes" | "taxLawUpdates";

/** One parsed release, with notes already mapped into the three standard groups. */
export interface ChangelogRelease {
  /** Version string, or `unreleased`. */
  readonly version: string;
  /** ISO date from the heading, or null. */
  readonly date: string | null;
  /** Feature notes. */
  readonly features: readonly string[];
  /** Bug-fix notes. */
  readonly bugFixes: readonly string[];
  /** Tax-law notes. */
  readonly taxLawUpdates: readonly string[];
}

interface MutableRelease {
  version: string;
  date: string | null;
  features: string[];
  bugFixes: string[];
  taxLawUpdates: string[];
}

interface ParseState {
  readonly releases: MutableRelease[];
  current: MutableRelease | null;
  group: ChangelogGroup | null;
}

const VERSION_HEADER =
  /^##\s+\[?v?(\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?)\]?(?:\s+-\s+(\d{4}-\d{2}-\d{2}))?\s*$/;
const UNRELEASED_HEADER = /^##\s+\[?unreleased\]?\s*$/i;
const SECTION_HEADER = /^###\s+(.+?)\s*$/;
const BULLET = /^\s*[-*+]\s+(.+?)\s*$/;
const MAX_CHANGELOG_CHARS = 1_048_576;
const NONE_NOTE = /^none(?:\s+in this release)?\.?$/i;

const SECTION_GROUPS: ReadonlyMap<string, ChangelogGroup> = new Map<string, ChangelogGroup>([
  ["added", "features"],
  ["features", "features"],
  ["new features", "features"],
  ["changed", "features"],
  ["fixed", "bugFixes"],
  ["bug fixes", "bugFixes"],
  ["bug fix", "bugFixes"],
  ["tax-law updates", "taxLawUpdates"],
  ["tax law updates", "taxLawUpdates"],
]);

/**
 * Parse Keep a Changelog markdown into release records.
 * Unreleased sections are kept with version `unreleased`. Never throws.
 *
 * @param markdown - Changelog text.
 */
export function parseChangelogMarkdown(markdown: unknown): ChangelogRelease[] {
  if (typeof markdown !== "string" || markdown.trim() === "") return [];
  const text = markdown.length > MAX_CHANGELOG_CHARS ? markdown.slice(0, MAX_CHANGELOG_CHARS) : markdown;
  const state: ParseState = { releases: [], current: null, group: null };
  for (const rawLine of text.split(/\r?\n/)) consumeChangelogLine(state, rawLine);
  if (state.current !== null) state.releases.push(state.current);
  return state.releases.map(freezeRelease);
}

function consumeChangelogLine(state: ParseState, rawLine: string): void {
  const line = rawLine.replace(/\s+$/, "");
  if (startReleaseIfHeader(state, line)) return;
  if (state.current === null) return;
  if (applySectionHeader(state, line)) return;
  appendBullet(state.current, state.group, line);
}

function startReleaseIfHeader(state: ParseState, line: string): boolean {
  const next = parseVersionHeader(line);
  if (next === null) return false;
  if (state.current !== null) state.releases.push(state.current);
  state.current = next;
  state.group = null;
  return true;
}

function parseVersionHeader(line: string): MutableRelease | null {
  if (UNRELEASED_HEADER.test(line)) return emptyMutable("unreleased", null);
  const match = VERSION_HEADER.exec(line);
  if (match === null || match[1] === undefined) return null;
  return emptyMutable(match[1], match[2] ?? null);
}

function applySectionHeader(state: ParseState, line: string): boolean {
  const match = SECTION_HEADER.exec(line);
  if (match === null || match[1] === undefined) return false;
  state.group = SECTION_GROUPS.get(normalizeSectionTitle(match[1])) ?? "features";
  return true;
}

function normalizeSectionTitle(title: string): string {
  return title.trim().toLowerCase().replace(/[:#]+$/g, "").trim();
}

function appendBullet(current: MutableRelease, group: ChangelogGroup | null, line: string): void {
  const match = BULLET.exec(line);
  if (match === null || match[1] === undefined) return;
  const item = match[1].trim();
  if (item === "" || NONE_NOTE.test(item)) return;
  current[group ?? "features"].push(item);
}

function emptyMutable(version: string, date: string | null): MutableRelease {
  return { version, date, features: [], bugFixes: [], taxLawUpdates: [] };
}

function freezeRelease(entry: MutableRelease): ChangelogRelease {
  return {
    version: entry.version,
    date: entry.date,
    features: entry.features,
    bugFixes: entry.bugFixes,
    taxLawUpdates: entry.taxLawUpdates,
  };
}

/**
 * Highest documented semver in parsed releases, ignoring Unreleased.
 *
 * @param releases - Parsed changelog releases.
 */
export function latestReleaseVersion(releases: readonly ChangelogRelease[]): string | null {
  let latest: string | null = null;
  for (const release of releases) {
    const version = normalizeVersion(release.version);
    if (version === null) continue;
    if (latest === null || compareVersionStrings(version, latest) > 0) latest = version;
  }
  return latest;
}
