import { mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { changelogDeltaHasNotes, computeChangelogDelta, latestDocumentedVersion } from "../src/changelogDelta.js";
import { formatChangelogDelta } from "../src/changelogFormat.js";
import { loadUserChangelogSource, readLocalChangelogMarkdown } from "../src/changelogLoad.js";
import { parseChangelogMarkdown } from "../src/changelogParse.js";
import { compareVersionStrings, normalizeVersion } from "../src/semver.js";
import { handleWhatsNewCommand } from "../src/whatsNewCli.js";
import { markVersionSeen, readLastSeenVersion, shouldShowWhatsNew } from "../src/whatsNewState.js";
import { cliMain } from "../src/cliMain.js";
import { realProcess } from "../src/feedbackSystem.js";

const CHANGELOG = [
  "# Changelog",
  "",
  "## [Unreleased]",
  "",
  "### Features",
  "- Unreleased note.",
  "",
  "## [0.4.0] - 2026-12-24",
  "",
  "### Features",
  "- Review flags.",
  "",
  "### Bug fixes",
  "- None in this release.",
  "",
  "### Tax-law updates",
  "- None in this release.",
  "",
  "## [0.3.0] - 2026-12-22",
  "",
  "### Added",
  "- Older feature.",
  "",
  "### Fixed",
  "- Older fix.",
  "",
].join("\n");

const dirs: string[] = [];
function tempDir(): string {
  const dir = mkdtempSync(path.join(tmpdir(), "whats-new-"));
  dirs.push(dir);
  return dir;
}

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

function capture(): { io: { out: (t: string) => void; err: (t: string) => void }; out: string[]; err: string[] } {
  const out: string[] = [];
  const err: string[] = [];
  return { io: { out: (t) => out.push(t), err: (t) => err.push(t) }, out, err };
}

describe("changelog parse and delta", () => {
  it("maps Added/Fixed headings into Features and Bug fixes", () => {
    const releases = parseChangelogMarkdown(CHANGELOG);
    expect(releases.map((r) => r.version)).toEqual(["unreleased", "0.4.0", "0.3.0"]);
    expect(releases[2]?.features).toContain("Older feature.");
    expect(releases[2]?.bugFixes).toContain("Older fix.");
    expect(latestDocumentedVersion(CHANGELOG)).toBe("0.4.0");
  });

  it("aggregates notes across versions", () => {
    const delta = computeChangelogDelta(CHANGELOG, "0.3.0", "0.4.0");
    expect(delta.features).toContain("Review flags.");
    expect(formatChangelogDelta(delta)).toContain("Features");
    expect(formatChangelogDelta(delta)).toContain("Tax-law updates");
  });

  it("returns an empty delta for invalid versions or sources", () => {
    expect(computeChangelogDelta(CHANGELOG, "nope", "0.4.0").features).toEqual([]);
    expect(computeChangelogDelta(null, "0.3.0", "0.4.0").releases).toEqual([]);
    expect(parseChangelogMarkdown("")).toEqual([]);
    expect(parseChangelogMarkdown(12)).toEqual([]);
  });

  it("loads a JSON array manifest and rejects a bad manifest", () => {
    const dir = tempDir();
    const good = path.join(dir, "ok.json");
    writeFileSync(good, JSON.stringify([{ version: "0.4.0", features: ["A"] }]));
    expect(loadUserChangelogSource(good)).toEqual([{ version: "0.4.0", features: ["A"] }]);
    const bad = path.join(dir, "bad.json");
    writeFileSync(bad, "{");
    expect(() => loadUserChangelogSource(bad)).toThrow(/JSON/);
    const obj = path.join(dir, "obj.json");
    writeFileSync(obj, JSON.stringify({ nope: true }));
    expect(() => loadUserChangelogSource(obj)).toThrow(/releases array/);
  });

  it("finds the packaged CHANGELOG.md from the CLI script path", () => {
    const root = path.resolve(".");
    const text = readLocalChangelogMarkdown({ scriptPath: path.join(root, "dist", "feedbackBin.js"), cwd: root });
    expect(text).toContain("## [0.4.0]");
    expect(readLocalChangelogMarkdown({ cwd: path.join(root, "missing-dir-xyz") })).toBeNull();
    expect(readLocalChangelogMarkdown({ scriptPath: "   " })).toBeNull();
    const dirChangelog = tempDir();
    mkdirSync(path.join(dirChangelog, "CHANGELOG.md"));
    expect(readLocalChangelogMarkdown({ cwd: dirChangelog })).toBeNull();
  });

  it("covers parser edge cases, JSON manifests, and empty deltas", () => {
    const undated = parseChangelogMarkdown("## [1.2.3]\n\n- Bare bullet.\n\n### Security:\n- Mapped to features.\n");
    expect(undated[0]?.date).toBeNull();
    expect(undated[0]?.features).toEqual(["Bare bullet.", "Mapped to features."]);
    const huge = "## [9.9.9]\n### Features\n- " + "x".repeat(1_048_600);
    expect(parseChangelogMarkdown(huge).length).toBeGreaterThan(0);

    expect(computeChangelogDelta(CHANGELOG, 1, "0.4.0").features).toEqual([]);
    expect(computeChangelogDelta(CHANGELOG, "0.3.0", 2).features).toEqual([]);
    const jsonDelta = computeChangelogDelta([
      null,
      "skip",
      { tag_name: "v0.4.0", date: "2026-12-24", added: ["From tag", ""], fixed: ["Fix"], taxLawUpdates: ["Rate table"] },
      { version: "nope", features: ["ignored"] },
    ], "0.3.0", "0.4.0");
    expect(jsonDelta.features).toContain("From tag");
    expect(jsonDelta.bugFixes).toContain("Fix");
    expect(jsonDelta.taxLawUpdates).toContain("Rate table");
    expect(changelogDeltaHasNotes(jsonDelta)).toBe(true);

    const empty = computeChangelogDelta("## [0.4.0]\n### Features\n- None in this release.\n", "0.4.0", "0.4.0");
    expect(formatChangelogDelta(empty)).toContain("No documented changes");
    expect(formatChangelogDelta({ ...empty, fromVersion: "nope", toVersion: "also-nope" })).toContain("nope");

    expect(computeChangelogDelta("## [1.2.3-01]\n### Features\n- Bad pre.\n", "1.0.0", "2.0.0").features).toEqual([]);
    expect(computeChangelogDelta([{ version: "0.4.0", features: "nope", bugFixes: ["Fix"] }], "0.3.0", "0.4.0").bugFixes).toEqual(["Fix"]);

    expect(compareVersionStrings("nope", "1.0.0")).toBe(0);
    expect(normalizeVersion(12)).toBeNull();
    expect(normalizeVersion("v1.2.3+build")).toBe("1.2.3");
    expect(normalizeVersion("not-a-version")).toBeNull();
  });

  it("loads JSON without a .json suffix and rejects oversized or missing files", () => {
    const dir = tempDir();
    const jsonish = path.join(dir, "releases.txt");
    writeFileSync(jsonish, JSON.stringify([{ version: "0.4.0", features: ["A"] }]));
    expect(loadUserChangelogSource(jsonish)).toEqual([{ version: "0.4.0", features: ["A"] }]);
    const wrapped = path.join(dir, "wrapped.txt");
    writeFileSync(wrapped, JSON.stringify({ releases: [{ version: "0.4.0" }] }));
    expect(loadUserChangelogSource(wrapped)).toEqual([{ version: "0.4.0" }]);
    const huge = path.join(dir, "huge.md");
    writeFileSync(huge, "x".repeat(1_048_577));
    expect(() => loadUserChangelogSource(huge)).toThrow(/too large/);
    expect(() => loadUserChangelogSource(path.join(dir, "missing.md"))).toThrow();
    expect(() => loadUserChangelogSource(dir)).toThrow(/directory|file/i);
    const primitive = path.join(dir, "primitive.json");
    writeFileSync(primitive, "null");
    expect(() => loadUserChangelogSource(primitive)).toThrow(/releases array/);
    const numberManifest = path.join(dir, "number.json");
    writeFileSync(numberManifest, "42");
    expect(() => loadUserChangelogSource(numberManifest)).toThrow(/releases array/);
  });

  it("stops walking for a package root after the depth limit", () => {
    const dir = tempDir();
    let nested = dir;
    for (const part of ["a", "b", "c", "d", "e", "f", "g"]) {
      nested = path.join(nested, part);
    }
    mkdirSync(nested, { recursive: true });
    expect(readLocalChangelogMarkdown({ scriptPath: path.join(nested, "cli.js"), cwd: path.join(dir, "no-changelog") })).toBeNull();
    expect(readLocalChangelogMarkdown({ scriptPath: path.join(path.parse(dir).root, "cli.js") })).toBeNull();
  });
});

describe("whats-new state and CLI", () => {
  it("shows first-launch notes, then stays quiet after --dismiss", () => {
    const dir = tempDir();
    const state = path.join(dir, "seen.json");
    const first = capture();
    expect(handleWhatsNewCommand(["--state", state], first.io, "0.4.0", { changelogMarkdown: CHANGELOG })).toBe(0);
    expect(first.out.join("")).toContain("Review flags.");
    expect(shouldShowWhatsNew(state, "0.4.0")).toBe(true);

    const dismissed = capture();
    expect(handleWhatsNewCommand(["--state", state, "--dismiss"], dismissed.io, "0.4.0")).toBe(0);
    expect(readLastSeenVersion(state)).toBe("0.4.0");
    expect(shouldShowWhatsNew(state, "0.4.0")).toBe(false);

    const again = capture();
    expect(handleWhatsNewCommand(["--state", state], again.io, "0.4.0", { changelogMarkdown: CHANGELOG })).toBe(0);
    expect(again.out.join("")).toContain("No unseen release notes");
  });

  it("prints JSON and help, and rejects missing state or values", () => {
    const dir = tempDir();
    const state = path.join(dir, "seen.json");
    const json = capture();
    expect(handleWhatsNewCommand(["--state", state, "--json"], json.io, "0.4.0", { changelogMarkdown: CHANGELOG })).toBe(0);
    expect(JSON.parse(json.out.join(""))).toMatchObject({ show: true, version: "0.4.0" });

    const help = capture();
    expect(handleWhatsNewCommand(["--help"], help.io, "0.4.0")).toBe(0);
    expect(help.out.join("")).toContain("--state");
    const shortHelp = capture();
    expect(handleWhatsNewCommand(["-h"], shortHelp.io, "0.4.0")).toBe(0);

    const missing = capture();
    expect(handleWhatsNewCommand([], missing.io, "0.4.0")).toBe(2);
    expect(missing.err.join("")).toContain("--state");

    const noValue = capture();
    expect(handleWhatsNewCommand(["--state"], noValue.io, "0.4.0")).toBe(2);
    expect(noValue.err.join("")).toContain("Missing value");
    const flagValue = capture();
    expect(handleWhatsNewCommand(["--state", "--json"], flagValue.io, "0.4.0")).toBe(2);

    const unknown = capture();
    expect(handleWhatsNewCommand(["--bogus"], unknown.io, "0.4.0")).toBe(2);
    expect(unknown.err.join("")).toContain("Unknown option");
  });

  it("refuses vault, secret, symlink, and file-as-parent state paths with exit 2", () => {
    const dir = tempDir();
    const vault = path.join(dir, "vault", "seen.json");
    mkdirSync(path.join(dir, "vault"));
    const vaultIo = capture();
    expect(handleWhatsNewCommand(["--state", vault], vaultIo.io, "0.4.0")).toBe(2);
    expect(vaultIo.err.join("")).toMatch(/vault|secret/i);

    const secret = path.join(dir, "secrets", "seen.json");
    const secretIo = capture();
    expect(handleWhatsNewCommand(["--state", secret, "--dismiss"], secretIo.io, "0.4.0")).toBe(2);

    const target = path.join(dir, "real.json");
    writeFileSync(target, "{}\n");
    const link = path.join(dir, "link.json");
    symlinkSync(target, link);
    const linkIo = capture();
    expect(handleWhatsNewCommand(["--state", link], linkIo.io, "0.4.0")).toBe(2);
    expect(linkIo.err.join("")).toMatch(/symlink/i);

    const fileParent = path.join(dir, "not-a-dir");
    writeFileSync(fileParent, "x");
    const child = path.join(fileParent, "seen.json");
    const parentIo = capture();
    expect(handleWhatsNewCommand(["--state", child], parentIo.io, "0.4.0")).toBe(2);
    expect(parentIo.err.join("")).toMatch(/parent is a file/i);
  });

  it("treats malformed state as unseen and refuses dismiss of a bad version", () => {
    const dir = tempDir();
    const state = path.join(dir, "seen.json");
    writeFileSync(state, "not-json");
    expect(readLastSeenVersion(state)).toBeNull();
    expect(markVersionSeen(state, "nope")).toBe(false);
    expect(shouldShowWhatsNew(state, "nope")).toBe(false);

    const oversized = path.join(dir, "big.json");
    writeFileSync(oversized, "x".repeat(5000));
    expect(readLastSeenVersion(oversized)).toBeNull();

    const vault = path.join(dir, "vault", "seen.json");
    expect(readLastSeenVersion(vault)).toBeNull();
    expect(markVersionSeen(vault, "0.4.0")).toBe(false);

    const blocked = path.join(dir, "blocked.json");
    mkdirSync(path.join(dir, ".blocked.json.tmp"));
    expect(markVersionSeen(blocked, "0.4.0")).toBe(false);

    expect(markVersionSeen(state, "0.3.0")).toBe(true);
    expect(shouldShowWhatsNew(state, "0.4.0")).toBe(true);
  });

  it("reports persist failure and empty notes", () => {
    const dir = tempDir();
    const blocked = path.join(dir, "blocked.json");
    mkdirSync(path.join(dir, ".blocked.json.tmp"));
    const persist = capture();
    expect(handleWhatsNewCommand(["--state", blocked, "--dismiss"], persist.io, "0.4.0")).toBe(2);
    expect(persist.err.join("")).toContain("Could not persist");

    const state = path.join(dir, "seen.json");
    const empty = capture();
    expect(handleWhatsNewCommand(["--state", state], empty.io, "0.4.0", { changelogMarkdown: "# Changelog\n" })).toBe(0);
    expect(empty.out.join("")).toContain("No documented changes");

    const local = capture();
    expect(handleWhatsNewCommand(["--state", path.join(dir, "local.json")], local.io, "0.4.0", { cwd: path.resolve(".") })).toBe(0);
    expect(local.out.join("").length).toBeGreaterThan(0);

    const missingNotes = capture();
    expect(handleWhatsNewCommand(["--state", path.join(dir, "missing-notes.json")], missingNotes.io, "0.4.0", { cwd: path.join(dir, "no-changelog") })).toBe(0);
    expect(missingNotes.out.join("")).toContain("No documented changes");
  });

  it("dispatches whats-new through cliMain", async () => {
    const dir = tempDir();
    const state = path.join(dir, "seen.json");
    const out: string[] = [];
    const err: string[] = [];
    const code = await cliMain(
      ["whats-new", "--state", state],
      { name: "sovereign-ooxml-text-extract", version: "0.4.0" },
      { out: (t) => out.push(t), err: (t) => err.push(t) },
      { proc: realProcess(), changelogMarkdown: CHANGELOG },
    );
    expect(code).toBe(0);
    expect(out.join("")).toContain("Review flags.");

    const cwdOut: string[] = [];
    const cwdCode = await cliMain(
      ["check-update"],
      { name: "sovereign-ooxml-text-extract", version: "0.4.0" },
      { out: (t) => cwdOut.push(t), err: () => undefined },
      { proc: realProcess(), cwd: path.resolve("."), update: { scriptPath: path.resolve("dist", "feedbackBin.js") } },
    );
    expect(cwdCode).toBe(0);
    expect(cwdOut.join("")).toContain("up to date");

    const emptyOut: string[] = [];
    const emptyErr: string[] = [];
    const emptyCode = await cliMain(
      [],
      { name: "sovereign-ooxml-text-extract", version: "0.4.0" },
      { out: (t) => emptyOut.push(t), err: (t) => emptyErr.push(t) },
      { proc: realProcess() },
    );
    expect(emptyCode).toBe(0);
    expect(emptyOut.join("")).toContain("Usage:");

    const helpCode = await cliMain(
      ["feedback", "--help"],
      { name: "sovereign-ooxml-text-extract", version: "0.4.0" },
      { out: () => undefined, err: () => undefined },
    );
    expect(helpCode).toBe(0);
  });

  it("writes dismiss JSON", () => {
    const dir = tempDir();
    const state = path.join(dir, "seen.json");
    const c = capture();
    expect(handleWhatsNewCommand(["--state", state, "--dismiss", "--json"], c.io, "0.4.0")).toBe(0);
    expect(JSON.parse(c.out.join(""))).toMatchObject({ dismissed: true, version: "0.4.0" });
    expect(readFileSync(state, "utf8")).toContain("0.4.0");
  });
});
