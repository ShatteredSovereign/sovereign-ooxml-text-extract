import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import {
  checkForUpdate,
  formatCheckUpdate,
  registryLatestUrl,
} from "../src/registryCheck.js";
import { changelogErrorDetail, compareAgainstChangelog, runCheckUpdate } from "../src/checkUpdate.js";
import { compareSemVer, parseSemVer } from "../src/semver.js";
import { cliMain } from "../src/cliMain.js";
import { realProcess } from "../src/feedbackSystem.js";
import type { CheckUpdateIo, RegistryFetcher, RegistryRequest } from "../src/registryCheck.js";
import { buildCli } from "./helpers/buildCli.js";

const pkg = { name: "sovereign-ooxml-text-extract", version: "1.2.3" };
const SAMPLE = [
  "# Changelog",
  "",
  "## [1.3.0] - 2026-12-26",
  "",
  "### Features",
  "- Added offline check-update.",
  "",
  "### Bug fixes",
  "- Fixed a parser crash.",
  "",
  "### Tax-law updates",
  "- None in this release.",
  "",
  "## [1.2.3] - 2026-12-24",
  "",
  "### Features",
  "- Current release.",
  "",
  "### Bug fixes",
  "- None in this release.",
  "",
  "### Tax-law updates",
  "- None in this release.",
  "",
].join("\n");

interface Call {
  url: string;
  init: RegistryRequest;
}

function answering(status: number, body: string): { fetcher: RegistryFetcher; calls: Call[] } {
  const calls: Call[] = [];
  const fetcher: RegistryFetcher = (url, init) => {
    calls.push({ url, init });
    return Promise.resolve({ status, text: () => Promise.resolve(body) });
  };
  return { fetcher, calls };
}

function manifest(version: unknown): string {
  return JSON.stringify({ name: pkg.name, version });
}

function capture(): { io: CheckUpdateIo; out: string[]; err: string[] } {
  const out: string[] = [];
  const err: string[] = [];
  return { io: { out: (t) => out.push(t), err: (t) => err.push(t) }, out, err };
}

function order(a: string, b: string): number {
  const left = parseSemVer(a);
  const right = parseSemVer(b);
  if (left === undefined || right === undefined) throw new Error("bad test version");
  return Math.sign(compareSemVer(left, right));
}

describe("parseSemVer", () => {
  it.each(["0.0.0", "1.2.3", "1.2.3-alpha", "1.2.3-alpha.1", "1.2.3-0.3.7", "1.2.3-x.7.z.92", "1.2.3+build.5", "1.2.3-rc.1+build"])("accepts %s", (v) => {
    expect(parseSemVer(v)?.major).toMatch(/^[0-9]+$/);
  });

  it.each([
    "", "1", "1.2", "1.2.3.4", "v1.2.3", "01.2.3", "1.02.3", "1.2.03", "1.2.3-", "1.2.3+", "1.2.3-alpha..1",
    "1.2.3-01", "1.2.3-a_b", "1.2.3+bad_build", "1.2.3 ", " 1.2.3", "1.2.x", "-1.2.3", "1.2.3-" + "a".repeat(300),
  ])("rejects %j", (v) => {
    expect(parseSemVer(v)).toBeUndefined();
  });
});

describe("compareSemVer", () => {
  const chain = ["1.0.0-alpha", "1.0.0-alpha.1", "1.0.0-alpha.beta", "1.0.0-beta", "1.0.0-beta.2", "1.0.0-beta.11", "1.0.0-rc.1", "1.0.0"];
  it("orders the semver.org precedence chain", () => {
    for (let i = 0; i < chain.length - 1; i += 1) {
      expect(order(chain[i]!, chain[i + 1]!)).toBe(-1);
      expect(order(chain[i + 1]!, chain[i]!)).toBe(1);
    }
  });

  it.each([
    ["1.0.0", "1.0.0", 0],
    ["1.0.0+a", "1.0.0+b", 0],
    ["2.0.0", "1.9.9", 1],
    ["1.2.0", "1.1.9", 1],
    ["1.0.2", "1.0.1", 1],
    ["1.0.0-beta.2", "1.0.0-beta.11", -1],
    ["1.0.0-1", "1.0.0-a", -1],
    ["1.0.0-alpha.1", "1.0.0-alpha", 1],
    ["9007199254740993.0.0", "9007199254740992.0.0", 1],
    ["1.0.0-9007199254740993", "1.0.0-9007199254740992", 1],
    ["1.0.0-99", "1.0.0-100", -1],
    ["1.0.0-alpha", "1.0.0-alpha", 0],
  ])("compares %s and %s as %i", (a, b, expected) => {
    expect(order(a, b)).toBe(expected);
  });
});

describe("registryLatestUrl", () => {
  it("uses the public registry over HTTPS", () => {
    expect(registryLatestUrl("sovereign-ooxml-text-extract")).toBe("https://registry.npmjs.org/sovereign-ooxml-text-extract/latest");
    expect(registryLatestUrl("@scope/name")).toBe("https://registry.npmjs.org/@scope%2Fname/latest");
  });
});

describe("checkForUpdate", () => {
  it("reports up to date when versions match, with one GET to the registry", async () => {
    const { fetcher, calls } = answering(200, manifest("1.2.3"));
    expect(await checkForUpdate(pkg, { fetcher })).toEqual({
      package: pkg.name, currentVersion: "1.2.3", latestVersion: "1.2.3", updateAvailable: false, status: "up-to-date",
    });
    expect(calls).toHaveLength(1);
    expect(calls[0]!.url).toBe("https://registry.npmjs.org/sovereign-ooxml-text-extract/latest");
    expect(calls[0]!.init.method).toBe("GET");
    expect(calls[0]!.init.redirect).toBe("error");
  });

  it.each([["1.2.4"], ["1.3.0"], ["2.0.0"], ["1.2.4-rc.1"]])("reports an update for a newer %s", async (latest) => {
    const { fetcher } = answering(200, manifest(latest));
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ status: "update-available", latestVersion: latest, updateAvailable: true });
  });

  it("reports an update when the installed version is an older prerelease of the latest", async () => {
    const { fetcher } = answering(200, manifest("2.0.0"));
    expect(await checkForUpdate({ ...pkg, version: "2.0.0-rc.1" }, { fetcher })).toMatchObject({ status: "update-available" });
  });

  it.each(["1.2.3-rc.1", "1.0.0", "0.9.0"])("reports up to date when the installed version is newer than latest %s", async (latest) => {
    const { fetcher } = answering(200, manifest(latest));
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ status: "up-to-date", updateAvailable: false, latestVersion: latest });
  });

  it("treats a prerelease latest older than the installed stable as up to date", async () => {
    const { fetcher } = answering(200, manifest("1.2.3-beta.2"));
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ status: "up-to-date" });
  });

  it("reports unpublished on HTTP 404", async () => {
    const { fetcher } = answering(404, "Not Found");
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ status: "unpublished", latestVersion: null });
  });

  it.each([429, 500, 503])("reports an error on HTTP %i", async (status) => {
    const { fetcher } = answering(status, "");
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ status: "error", error: "the npm registry answered with HTTP " + String(status) });
  });

  it.each(["not json", "", "[]", "null", "42", "{}", '{"version": 3}', '{"version": "latest"}'])("reports an error for an unusable body %j", async (body) => {
    const { fetcher } = answering(200, body);
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ status: "error" });
  });

  it("refuses an oversized response", async () => {
    const { fetcher } = answering(200, '{"version":"1.2.3","pad":"' + "x".repeat(1024 * 1024) + '"}');
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ status: "error", error: "the npm registry response was too large" });
  });

  it("reports a network failure without a stack trace", async () => {
    const fetcher: RegistryFetcher = () => Promise.reject(new TypeError("fetch failed", { cause: new Error("getaddrinfo ENOTFOUND registry.npmjs.org") }));
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ status: "error", error: "could not reach the npm registry (getaddrinfo ENOTFOUND registry.npmjs.org)" });
  });

  it.each([
    [new Error("plain failure"), "plain failure"],
    [new Error(""), "network error"],
    ["a string", "network error"],
    [new Error("first line\nsecond"), "first line"],
  ])("describes failure %j as %s", async (thrown, expected) => {
    // eslint-disable-next-line @typescript-eslint/prefer-promise-reject-errors -- a fetcher may reject with a non-Error; the check must cope.
    const fetcher: RegistryFetcher = () => new Promise((_resolve, reject) => { reject(thrown); });
    expect(await checkForUpdate(pkg, { fetcher })).toMatchObject({ error: "could not reach the npm registry (" + expected + ")" });
  });

  it("gives up at the time limit", async () => {
    const fetcher: RegistryFetcher = (_url, init) =>
      new Promise((_resolve, reject) => {
        init.signal.addEventListener("abort", () => {
          reject(new Error("aborted"));
        });
      });
    const started = Date.now();
    expect(await checkForUpdate(pkg, { fetcher, timeoutMs: 50 })).toMatchObject({ status: "error" });
    expect(Date.now() - started).toBeLessThan(2000);
  });

  it("does not call the registry when the installed version is not a semantic version", async () => {
    const { fetcher, calls } = answering(200, manifest("1.2.3"));
    expect(await checkForUpdate({ ...pkg, version: "unknown" }, { fetcher })).toMatchObject({ status: "error" });
    expect(calls).toHaveLength(0);
  });

  it.each(["../evil", "Name", "", "a/b", "@scope", "a b"])("does not call the registry for an invalid package name %j", async (name) => {
    const { fetcher, calls } = answering(200, manifest("1.2.3"));
    expect(await checkForUpdate({ ...pkg, name }, { fetcher })).toMatchObject({ status: "error" });
    expect(calls).toHaveLength(0);
  });

  it("rejects an overlong package name", async () => {
    const { fetcher, calls } = answering(200, manifest("1.2.3"));
    expect(await checkForUpdate({ ...pkg, name: "a".repeat(215) }, { fetcher })).toMatchObject({ status: "error" });
    expect(calls).toHaveLength(0);
  });
});

describe("default fetcher", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("uses the built-in fetch", async () => {
    const spy = vi.fn(() => Promise.resolve(new Response(manifest("1.2.3"), { status: 200 })));
    vi.stubGlobal("fetch", spy);
    expect(await checkForUpdate(pkg)).toMatchObject({ status: "up-to-date" });
    expect(spy).toHaveBeenCalledTimes(1);
  });
});

describe("formatCheckUpdate", () => {
  it("says when the installed version is ahead of the registry", () => {
    expect(formatCheckUpdate({ package: "p", currentVersion: "2.0.0", latestVersion: "1.0.0", updateAvailable: false, status: "up-to-date" }).text)
      .toBe("p 2.0.0 is newer than the npm latest (1.0.0).\n");
  });

  it("handles a missing latest version without throwing", () => {
    expect(formatCheckUpdate({ package: "p", currentVersion: "2.0.0", latestVersion: null, updateAvailable: false, status: "up-to-date" }).text).toContain("up to date");
    expect(formatCheckUpdate({ package: "p", currentVersion: "2.0.0", latestVersion: null, updateAvailable: true, status: "update-available" }).text).toContain("Update available");
    expect(formatCheckUpdate({ package: "p", currentVersion: "2.0.0", latestVersion: null, updateAvailable: false, status: "error" }))
      .toEqual({ text: "Could not check for updates: unknown error.\n", isError: true });
    expect(formatCheckUpdate({ package: "p", currentVersion: "2.0.0", latestVersion: null, updateAvailable: false, status: "unpublished" }).text)
      .toContain("no published version");
  });
});

describe("offline runCheckUpdate", () => {
  it("prints up to date from injected changelog markdown and never needs a fetcher", () => {
    const c = capture();
    expect(runCheckUpdate([], { ...pkg, version: "1.3.0" }, c.io, { changelogMarkdown: SAMPLE })).toBe(0);
    expect(c.out.join("")).toContain("is up to date");
  });

  it("prints a multi-version delta grouped by Features, Bug fixes, and Tax-law updates", () => {
    const c = capture();
    expect(runCheckUpdate([], { ...pkg, version: "1.2.3" }, c.io, { changelogMarkdown: SAMPLE })).toBe(0);
    const older = capture();
    expect(runCheckUpdate([], { ...pkg, version: "1.2.0" }, older.io, { changelogMarkdown: SAMPLE })).toBe(0);
    const text = older.out.join("");
    expect(text).toContain("Update available: 1.2.0 -> 1.3.0");
    expect(text).toContain("Features");
    expect(text).toContain("Bug fixes");
    expect(text).toContain("Tax-law updates");
    expect(text).toContain("Added offline check-update.");
  });

  it("prints JSON with the changelog delta", () => {
    const c = capture();
    expect(runCheckUpdate(["--json"], { ...pkg, version: "1.2.0" }, c.io, { changelogMarkdown: SAMPLE })).toBe(0);
    const parsed = JSON.parse(c.out.join("")) as { status: string; changelogDelta: { features: string[] } };
    expect(parsed.status).toBe("update-available");
    expect(parsed.changelogDelta.features).toContain("Added offline check-update.");
  });

  it.each([["--help"], ["-h"]])("%s prints help", (flag) => {
    const c = capture();
    expect(runCheckUpdate([flag], pkg, c.io, { changelogMarkdown: SAMPLE })).toBe(0);
    expect(c.out.join("")).toContain("offline");
  });

  it.each([["--bogus"], ["extra"], ["--json=1"], ["-Z"]])("rejects %s with exit 2", (arg) => {
    const c = capture();
    expect(runCheckUpdate([arg], pkg, c.io, { changelogMarkdown: SAMPLE })).toBe(2);
    expect(c.err.join("")).toContain("check-update does not accept");
  });

  it.each([["--changelog"], ["--manifest"]])("rejects %s with a missing value", (flag) => {
    const c = capture();
    expect(runCheckUpdate([flag], pkg, c.io)).toBe(2);
    expect(c.err.join("")).toContain("Missing value");
  });

  it("rejects --changelog and --manifest together", () => {
    const c = capture();
    expect(runCheckUpdate(["--changelog", "a.md", "--manifest", "b.json"], pkg, c.io)).toBe(2);
    expect(c.err.join("")).toContain("not both");
  });

  it("reports an error when the changelog has no version", () => {
    const c = capture();
    expect(runCheckUpdate([], pkg, c.io, { changelogMarkdown: "# Changelog\n" })).toBe(2);
    expect(compareAgainstChangelog("# Changelog\n", pkg).status).toBe("error");
  });

  it("reads a user-specified changelog file", () => {
    const dir = mkdtempSync(path.join(tmpdir(), "changelog-"));
    try {
      const file = path.join(dir, "CHANGELOG.md");
      writeFileSync(file, SAMPLE);
      const c = capture();
      expect(runCheckUpdate(["--changelog", file], { ...pkg, version: "1.2.0" }, c.io)).toBe(0);
      expect(c.out.join("")).toContain("1.3.0");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("reads a JSON release manifest", () => {
    const dir = mkdtempSync(path.join(tmpdir(), "manifest-"));
    try {
      const file = path.join(dir, "releases.json");
      writeFileSync(file, JSON.stringify({ releases: [{ version: "1.3.0", features: ["From manifest"] }] }));
      const c = capture();
      expect(runCheckUpdate(["--manifest", file, "--json"], { ...pkg, version: "1.2.0" }, c.io)).toBe(0);
      expect(c.out.join("")).toContain("From manifest");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it("refuses a vault changelog path", () => {
    const c = capture();
    expect(runCheckUpdate(["--changelog", path.join("vault", "CHANGELOG.md")], pkg, c.io)).toBe(2);
    expect(c.err.join("")).toMatch(/vault|secret/i);
  });

  it("reads the local changelog when no markdown is injected", () => {
    const c = capture();
    expect(runCheckUpdate([], { ...pkg, version: "0.4.0" }, c.io, { cwd: path.resolve("."), scriptPath: path.resolve("dist", "feedbackBin.js") })).toBe(0);
    expect(c.out.join("")).toContain("up to date");
  });

  it("prints JSON and exits 2 when the changelog has no version", () => {
    const c = capture();
    expect(runCheckUpdate(["--json"], pkg, c.io, { changelogMarkdown: "# Changelog\n" })).toBe(2);
    expect(JSON.parse(c.out.join(""))).toMatchObject({ status: "error" });
  });

  it("rejects a missing changelog file", () => {
    const c = capture();
    expect(runCheckUpdate(["--changelog", path.join(tmpdir(), "missing-changelog-xyz.md")], pkg, c.io)).toBe(2);
    expect(c.err.join("")).toContain("Could not read changelog");
  });

  it("rejects a flag used as a changelog value", () => {
    const c = capture();
    expect(runCheckUpdate(["--changelog", "--json"], pkg, c.io)).toBe(2);
    expect(c.err.join("")).toContain("Missing value");
  });

  it("reports an error when no local changelog can be found", () => {
    const c = capture();
    expect(runCheckUpdate([], pkg, c.io, { cwd: path.join(tmpdir(), "missing-changelog-root-xyz") })).toBe(2);
    expect(c.err.join("")).toContain("did not include a version");
  });

  it("describes a non-Error changelog read failure", () => {
    expect(changelogErrorDetail("nope")).toBe("could not read the changelog");
    expect(changelogErrorDetail(new Error("missing"))).toBe("missing");
  });
});

describe("no automatic network use", () => {
  const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
  beforeAll(() => {
    buildCli(root);
  }, 120_000);

  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("only registryCheck.ts calls fetch", () => {
    const files: string[] = [];
    const walk = (dir: string): void => {
      for (const entry of readdirSync(dir, { withFileTypes: true })) {
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) walk(full);
        else if (entry.name.endsWith(".ts")) files.push(full);
      }
    };
    walk(path.join(root, "src"));
    const callers = files.filter((f) => /\bfetch\s*\(/.test(readFileSync(f, "utf8"))).map((f) => path.relative(root, f).replaceAll("\\", "/"));
    expect(callers).toEqual(["src/registryCheck.ts"]);
  });

  it("normal CLI commands and check-update never call fetch", () => {
    const dir = mkdtempSync(path.join(tmpdir(), "guardrails-fetch-"));
    try {
      const log = path.join(dir, "calls.txt");
      const preload = path.join(dir, "record-fetch.mjs");
      writeFileSync(preload, [
        'import { appendFileSync } from "node:fs";',
        "globalThis.fetch = (url) => {",
        "  appendFileSync(process.env.FETCH_LOG, String(url) + String.fromCharCode(10));",
        '  return Promise.resolve(new Response(JSON.stringify({ version: "9.9.9" }), { status: 200 }));',
        "};",
        "",
      ].join("\n"));
      const bin = path.join(root, "dist", "feedbackBin.js");
      const runBin = (args: string[]): { status: number | null; stdout: string } => {
        const result = spawnSync(process.execPath, ["--import", pathToFileURL(preload).href, bin, ...args], {
          cwd: root, encoding: "utf8", env: { ...process.env, FETCH_LOG: log },
        });
        return { status: result.status, stdout: result.stdout };
      };
      const calls = (): string[] => (existsSync(log) ? readFileSync(log, "utf8").trim().split("\n").filter((l) => l !== "") : []);
      for (const args of [["--help"], [], ["--version"], ["extract", "--help"], ["feedback", "--help"], ["frobnicate"], ["check-update", "--help"], ["check-update", "--json"]]) {
        runBin(args);
      }
      expect(calls()).toEqual([]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe("cliMain dispatch", () => {
  const proc = realProcess();
  async function main(argv: string[]): Promise<{ code: number; out: string; err: string }> {
    const out: string[] = [];
    const err: string[] = [];
    const code = await cliMain(argv, pkg, { out: (t) => out.push(t), err: (t) => err.push(t) }, { proc, changelogMarkdown: SAMPLE });
    return { code, out: out.join(""), err: err.join("") };
  }

  it("routes check-update to the local changelog", async () => {
    expect(await main(["check-update"])).toMatchObject({ code: 0, err: "" });
    expect((await main(["check-update"])).out).toContain("Update available: 1.2.3 -> 1.3.0");
  });

  it("lists check-update and whats-new in the top-level help", async () => {
    const result = await main(["--help"]);
    expect(result.out).toContain("check-update [--json]");
    expect(result.out).toContain("whats-new --state <file>");
  });
});
