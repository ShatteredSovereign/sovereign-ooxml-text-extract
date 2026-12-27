/**
 * Multi-version changelog delta aggregator. Fail-safe: invalid input yields an empty delta.
 *
 * @packageDocumentation
 */

import { parseChangelogMarkdown, latestReleaseVersion } from "./changelogParse.js";
import type { ChangelogRelease } from "./changelogParse.js";
import { compareVersionStrings, normalizeVersion } from "./semver.js";

/** Aggregated notes between two versions, plus per-release metadata. */
export interface ChangelogDelta {
  /** Baseline version. */
  readonly fromVersion: string;
  /** Target version. */
  readonly toVersion: string;
  /** Releases included in the delta, newest first. */
  readonly releases: readonly ChangelogRelease[];
  /** Aggregated feature notes. */
  readonly features: readonly string[];
  /** Aggregated bug-fix notes. */
  readonly bugFixes: readonly string[];
  /** Aggregated tax-law notes. */
  readonly taxLawUpdates: readonly string[];
}

/**
 * Aggregate every release strictly greater than `fromVersion` and less than or
 * equal to `toVersion`. Never throws.
 *
 * @param source - Keep a Changelog markdown or a JSON release array.
 * @param fromVersion - Exclusive baseline.
 * @param toVersion - Inclusive target.
 */
export function computeChangelogDelta(
  source: unknown,
  fromVersion: unknown,
  toVersion: unknown,
): ChangelogDelta {
  const from = typeof fromVersion === "string" ? fromVersion : "";
  const to = typeof toVersion === "string" ? toVersion : "";
  const fromNorm = normalizeVersion(from);
  const toNorm = normalizeVersion(to);
  if (fromNorm === null || toNorm === null) return emptyDelta(from, to);
  return buildDelta(from, to, selectDeltaReleases(loadReleases(source), fromNorm, toNorm));
}

/**
 * Return true when a delta contains at least one grouped note.
 *
 * @param delta - Aggregated changelog delta.
 */
export function changelogDeltaHasNotes(delta: ChangelogDelta): boolean {
  return delta.features.length + delta.bugFixes.length + delta.taxLawUpdates.length > 0;
}

/**
 * Highest documented semver in a changelog or release-manifest source, or null.
 *
 * @param source - Markdown or JSON release list.
 */
export function latestDocumentedVersion(source: unknown): string | null {
  return latestReleaseVersion(loadReleases(source));
}

function loadReleases(source: unknown): ChangelogRelease[] {
  if (typeof source === "string") return parseChangelogMarkdown(source);
  if (Array.isArray(source)) return parseReleaseArray(source);
  return [];
}

function parseReleaseArray(source: readonly unknown[]): ChangelogRelease[] {
  const releases: ChangelogRelease[] = [];
  for (const item of source) {
    const release = asRelease(item);
    if (release !== null) releases.push(release);
  }
  return releases;
}

function asRelease(item: unknown): ChangelogRelease | null {
  if (typeof item !== "object" || item === null) return null;
  const record = item as Record<string, unknown>;
  const version = normalizeVersion(record["version"] ?? record["tag_name"]);
  if (version === null) return null;
  return {
    version,
    date: typeof record["date"] === "string" ? record["date"] : null,
    features: stringList(record["features"] ?? record["added"]),
    bugFixes: stringList(record["bugFixes"] ?? record["fixed"]),
    taxLawUpdates: stringList(record["taxLawUpdates"]),
  };
}

function stringList(value: unknown): string[] {
  if (!Array.isArray(value)) return [];
  return value.filter((item): item is string => typeof item === "string" && item.trim() !== "");
}

function selectDeltaReleases(
  releases: readonly ChangelogRelease[],
  fromNorm: string,
  toNorm: string,
): ChangelogRelease[] {
  const selected = releases.filter((release) => isReleaseInDelta(release, fromNorm, toNorm));
  selected.sort((a, b) => compareVersionStrings(b.version, a.version));
  return selected;
}

function isReleaseInDelta(release: ChangelogRelease, fromNorm: string, toNorm: string): boolean {
  if (release.version === "unreleased") return false;
  const version = normalizeVersion(release.version);
  if (version === null) return false;
  return compareVersionStrings(version, fromNorm) > 0 && compareVersionStrings(version, toNorm) <= 0;
}

function buildDelta(from: string, to: string, releases: readonly ChangelogRelease[]): ChangelogDelta {
  return {
    fromVersion: from,
    toVersion: to,
    releases,
    features: flattenGroup(releases, "features"),
    bugFixes: flattenGroup(releases, "bugFixes"),
    taxLawUpdates: flattenGroup(releases, "taxLawUpdates"),
  };
}

function flattenGroup(
  releases: readonly ChangelogRelease[],
  group: "features" | "bugFixes" | "taxLawUpdates",
): string[] {
  const items: string[] = [];
  for (const release of releases) items.push(...release[group]);
  return items;
}

function emptyDelta(fromVersion: string, toVersion: string): ChangelogDelta {
  return { fromVersion, toVersion, releases: [], features: [], bugFixes: [], taxLawUpdates: [] };
}
