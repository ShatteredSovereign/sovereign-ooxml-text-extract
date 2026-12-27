/** Unknown flags, missing values, and invalid subcommands fail closed with exit 2. */
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { beforeAll, describe, expect, it } from "vitest";
import { cliMain } from "../src/cliMain.js";
import { realProcess } from "../src/feedbackSystem.js";
import { buildCli } from "./helpers/buildCli.js";

const pkg = { name: "sovereign-ooxml-text-extract", version: "1.2.3" };
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const bin = path.join(root, "dist", "feedbackBin.js");

async function main(argv: string[]): Promise<{ code: number; out: string; err: string }> {
  const out: string[] = [];
  const err: string[] = [];
  const code = await cliMain(argv, pkg, { out: (t) => out.push(t), err: (t) => err.push(t) }, { proc: realProcess() });
  return { code, out: out.join(""), err: err.join("") };
}

const UNKNOWN = ["--bogus", "-Z", "--unknown=1"] as const;

describe("top-level meta flags reject unknown trailing arguments", () => {
  it("shows help for --help, -h and help", async () => {
    for (const argv of [["--help"], ["-h"], ["help"]]) {
      const result = await main(argv);
      expect(result.code).toBe(0);
      expect(result.out).toContain("extract <file>");
      expect(result.err).toBe("");
    }
  });

  it.each(UNKNOWN)("rejects %s after --help, -h, help, --version and -v", async (flag) => {
    for (const lead of ["--help", "-h", "help", "--version", "-v"]) {
      const result = await main([lead, flag]);
      expect(result.code).toBe(2);
      expect(result.err).toContain("Unknown option:");
      expect(result.err).toContain(flag);
      expect(result.out).toBe("");
    }
  });

  it("rejects a trailing positional after --help", async () => {
    const result = await main(["--help", "extra"]);
    expect(result.code).toBe(2);
    expect(result.err).toContain("Unknown option: extra");
  });

  it("rejects a top-level unknown flag or subcommand with exit 2", async () => {
    const flag = await main(["--bogus"]);
    expect(flag.code).toBe(2);
    expect(flag.err).toContain("Unknown option: --bogus");
    const shortFlag = await main(["-Z"]);
    expect(shortFlag.code).toBe(2);
    const command = await main(["frobnicate"]);
    expect(command.code).toBe(2);
    expect(command.err).toContain("Unknown command: frobnicate");
  });
});

describe("subcommand unknown flags fail closed", () => {
  it.each([
    ["extract", "--bogus"],
    ["extract", "--help", "--bogus"],
    ["extract", "--version", "-Z"],
    ["extract", "--unknown=1"],
    ["extract", "--format"],
    ["feedback", "--bogus"],
    ["feedback", "--help", "-Z"],
    ["feedback", "--unknown=1"],
    ["feedback", "--title"],
    ["check-update", "--bogus"],
    ["check-update", "--help", "--bogus"],
    ["check-update", "-h", "-Z"],
    ["check-update", "--help", "--unknown=1"],
    ["check-update", "--changelog"],
    ["check-update", "--manifest"],
    ["update", "--bogus"],
    ["update", "--help", "--bogus"],
    ["update", "-h", "-Z"],
    ["update", "--unknown=1"],
    ["whats-new", "--bogus"],
    ["whats-new", "--state"],
    ["whats-new", "-Z"],
  ])("rejects %j", async (...argv) => {
    const result = await main(argv);
    expect(result.code).toBe(2);
    if (argv[0] !== "feedback") {
      expect(result.err.length).toBeGreaterThan(0);
      expect(result.out).toBe("");
    }
  });
});

describe("built CLI unknown-flag probe", () => {
  beforeAll(() => {
    buildCli(root);
  }, 120_000);

  it("rejects trailing unknown flags on the packaged binary", () => {
    const cases: readonly (readonly string[])[] = [
      ["--help", "--bogus"],
      ["--version", "-Z"],
      ["help", "--unknown=1"],
      ["--bogus"],
      ["-Z"],
      ["not-a-command"],
      ["extract", "--help", "--bogus"],
      ["extract", "--format"],
      ["feedback", "--help", "-Z"],
      ["check-update", "--help", "--unknown=1"],
      ["check-update", "--changelog"],
      ["update", "--help", "--bogus"],
      ["whats-new", "--state"],
      ["whats-new", "--bogus"],
    ];
    for (const args of cases) {
      const result = spawnSync(process.execPath, [bin, ...args], { encoding: "utf8" });
      expect(result.status, args.join(" ")).toBe(2);
      expect(result.stderr.length).toBeGreaterThan(0);
      expect(result.stdout).toBe("");
    }
  });
});
