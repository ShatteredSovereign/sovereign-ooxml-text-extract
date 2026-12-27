/**
 * Format a changelog delta as a concise What's New report grouped by
 * Features, Bug fixes, and Tax-law updates.
 *
 * @packageDocumentation
 */

import type { ChangelogDelta } from "./changelogDelta.js";
import { changelogDeltaHasNotes } from "./changelogDelta.js";
import { normalizeVersion } from "./semver.js";

const GROUP_TITLES = [
  ["features", "Features"],
  ["bugFixes", "Bug fixes"],
  ["taxLawUpdates", "Tax-law updates"],
] as const;

/**
 * Render a What's New report for `delta` as plain text. Never throws.
 *
 * @param delta - Aggregated changelog delta.
 */
export function formatChangelogDelta(delta: ChangelogDelta): string {
  const lines = [
    "What's New (" + displayVersion(delta.fromVersion) + " -> " + displayVersion(delta.toVersion) + ")",
    "",
  ];
  if (!changelogDeltaHasNotes(delta)) {
    lines.push("No documented changes in this range.");
    return lines.join("\n") + "\n";
  }
  appendTextGroups(lines, delta);
  return lines.join("\n") + "\n";
}

function appendTextGroups(lines: string[], delta: ChangelogDelta): void {
  for (const [key, title] of GROUP_TITLES) {
    lines.push(title);
    const items = delta[key];
    if (items.length === 0) lines.push("- None in this range.");
    else for (const item of items) lines.push("- " + item);
    lines.push("");
  }
  lines.pop();
}

function displayVersion(raw: string): string {
  const normalized = normalizeVersion(raw);
  return normalized === null ? raw : normalized;
}
