/** Tests for the extract command: argument parsing, bounded reads and the command itself. */
import { chmodSync, closeSync, fstatSync, openSync, readSync, mkdirSync, mkdtempSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { MAX_INPUT_BYTES, parseExtractArgs } from "../src/cliArgs.js";
import { problemOf, readBounded, runExtract, sanitize } from "../src/extractCli.js";
import type { FileOps } from "../src/extractCli.js";
import { cliMain } from "../src/cliMain.js";
import type { ExtractIo } from "../src/extractCli.js";
import { realProcess } from "../src/feedbackSystem.js";
import { buildZip } from "./helpers/zip.js";

let dir: string;
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "extract-cli-"));
});
afterAll(() => {
  rmSync(dir, { recursive: true, force: true });
});

const docx = (text: string): Buffer =>
  buildZip([{ name: "word/document.xml", content: "<w:p><w:r><w:t>" + text + "</w:t></w:r></w:p>" }]);

function file(name: string, content: Buffer | string): string {
  const path = join(dir, name);
  writeFileSync(path, content);
  return path;
}

function run(argv: string[]): { code: number; out: string; err: string } {
  const out: string[] = [];
  const err: string[] = [];
  const io: ExtractIo = { out: (t) => out.push(t), err: (t) => err.push(t) };
  const code = runExtract(argv, io, { version: "9.9.9", command: "tool" });
  return { code, out: out.join(""), err: err.join("") };
}

describe("parseExtractArgs", () => {
  it("takes a file, with the format from its extension", () => {
    expect(parseExtractArgs(["a.docx"])).toEqual({ kind: "extract", file: "a.docx", json: false, format: "docx", review: false });
    expect(parseExtractArgs(["--json", "b.XLSM"])).toEqual({ kind: "extract", file: "b.XLSM", json: true, format: "xlsx", review: false });
    expect(parseExtractArgs(["c.pptm", "--json"])).toEqual({ kind: "extract", file: "c.pptm", json: true, format: "pptx", review: false });
    expect(parseExtractArgs(["C:\\docs\\d.xlsx"])).toMatchObject({ format: "xlsx" });
  });

  it("lets --format override the extension", () => {
    expect(parseExtractArgs(["upload.bin", "--format", "pptx"])).toMatchObject({ format: "pptx" });
    expect(parseExtractArgs(["upload.bin", "--format=docx"])).toMatchObject({ format: "docx" });
  });

  it("recognises help and version", () => {
    expect(parseExtractArgs(["--help"])).toEqual({ kind: "help" });
    expect(parseExtractArgs(["-h", "x.docx"])).toEqual({ kind: "help" });
    expect(parseExtractArgs(["-v"])).toEqual({ kind: "version" });
    expect(parseExtractArgs(["--version"])).toEqual({ kind: "version" });
  });

  it("rejects missing files, extra files, unknown formats and unknown options", () => {
    expect(parseExtractArgs([])).toMatchObject({ kind: "error", message: "extract needs a file." });
    expect(parseExtractArgs(["a.docx", "b.docx"])).toMatchObject({ kind: "error", message: "extract reads one file at a time." });
    expect(parseExtractArgs(["a.bin"])).toMatchObject({ kind: "error" });
    expect(parseExtractArgs([".docx"])).toMatchObject({ kind: "error" });
    expect(parseExtractArgs(["noext"])).toMatchObject({ kind: "error" });
    expect(parseExtractArgs(["a.docx", "--format", "pdf"])).toMatchObject({ kind: "error", message: "--format must be docx, xlsx or pptx." });
    expect(parseExtractArgs(["a.docx", "--bogus"])).toMatchObject({ kind: "error" });
    expect(parseExtractArgs(["a.docx", "--format"])).toMatchObject({ kind: "error" });
    expect(parseExtractArgs(["a.docx", "--fail-on-review=bogus"])).toMatchObject({ kind: "error" });
  });

  it("parses --review and --fail-on-review options", () => {
    expect(parseExtractArgs(["a.docx", "--review"])).toEqual({
      kind: "extract",
      file: "a.docx",
      json: false,
      format: "docx",
      review: true,
    });
    expect(parseExtractArgs(["a.docx", "--fail-on-review"])).toEqual({
      kind: "extract",
      file: "a.docx",
      json: false,
      format: "docx",
      review: true,
      failOnReview: "review_required",
    });
    expect(parseExtractArgs(["--fail-on-review=review_recommended", "a.docx"])).toEqual({
      kind: "extract",
      file: "a.docx",
      json: false,
      format: "docx",
      review: true,
      failOnReview: "review_recommended",
    });
    expect(parseExtractArgs(["--format", "docx", "--", "--fail-on-review"])).toEqual({
      kind: "extract",
      file: "--fail-on-review",
      json: false,
      format: "docx",
      review: false,
    });
  });
});

describe("readBounded", () => {
  it("reads a regular file whole", () => {
    const path = file("small.bin", "hello");
    expect(readBounded(path)).toEqual({ bytes: Buffer.from("hello") });
  });

  it("refuses a file over the limit without reading it, and accepts one exactly at it", () => {
    const path = file("limit.bin", "12345");
    expect(readBounded(path, 4)).toEqual({ problem: "too-large" });
    expect(readBounded(path, 5)).toEqual({ bytes: Buffer.from("12345") });
  });

  it("reports missing files, directories and paths through a file", () => {
    expect(readBounded(join(dir, "nope.docx"))).toEqual({ problem: "missing" });
    expect(readBounded(dir)).toEqual({ problem: "not-a-file" });
    const path = file("plain.txt", "x");
    expect(readBounded(join(path, "child.docx"))).toEqual({ problem: "missing" });
  });

  it("reports a read that fails after the file was opened", () => {
    const path = file("fails.bin", "abc");
    const ops: FileOps = {
      ...NODE_FILES,
      read: () => {
        throw Object.assign(new Error("EIO"), { code: "EIO" });
      },
    };
    expect(readBounded(path, 100, ops)).toEqual({ problem: "unreadable" });
  });

  it("refuses a file that grows past the limit after its size was checked", () => {
    const path = file("grows.bin", "abc");
    const ops: FileOps = { ...NODE_FILES, stat: () => ({ isFile: () => true, size: 1 }) };
    expect(readBounded(path, 2, ops)).toEqual({ problem: "too-large" });
  });

  it("follows a symlink to a regular file", () => {
    const target = file("target.bin", "abc");
    const link = join(dir, "link.bin");
    symlinkSync(target, link);
    expect(readBounded(link)).toEqual({ bytes: Buffer.from("abc") });
  });

  it("reports a file it may not open as denied", (context) => {
    const path = file("secret.bin", "abc");
    chmodSync(path, 0o000);
    const result = readBounded(path);
    chmodSync(path, 0o600);
    if (!("problem" in result)) context.skip(); // running as root, which bypasses permissions
    expect(result).toEqual({ problem: "denied" });
  });
});

const NODE_FILES: FileOps = {
  open: (path) => openSync(path, "r"),
  stat: (fd) => fstatSync(fd),
  read: (fd, buffer, offset, length) => readSync(fd, buffer, offset, length, null),
  close: (fd) => {
    closeSync(fd);
  },
};

describe("problemOf", () => {
  const coded = (code: string): Error => Object.assign(new Error(code), { code });

  it("maps file-system error codes to plain reasons and never repeats the system's message", () => {
    expect(["ENOENT", "ENOTDIR"].map((c) => problemOf(coded(c)))).toEqual(["missing", "missing"]);
    expect(["EACCES", "EPERM"].map((c) => problemOf(coded(c)))).toEqual(["denied", "denied"]);
    expect(problemOf(coded("EISDIR"))).toBe("not-a-file");
    expect(problemOf(coded("EIO"))).toBe("unreadable");
    expect(problemOf(null)).toBe("unreadable");
    expect(problemOf("ENOENT")).toBe("unreadable");
  });
});

describe("sanitize", () => {
  it("hides the home directory, escapes control and bidi characters, and cuts long text", () => {
    expect(sanitize("/home/me/a.docx", "/home/me")).toBe("~/a.docx");
    expect(sanitize("a\u001b[31m\nb\u202ec", "/home/me")).toBe("a\\u001b[31m\\u000ab\\u202ec");
    expect(sanitize("x".repeat(250), "/home/me")).toBe("x".repeat(200) + "...");
    expect(sanitize("/a/b", "/")).toBe("/a/b");
  });
});

describe("runExtract", () => {
  it("prints the text of a document", () => {
    const path = file("report.docx", docx("Hello"));
    expect(run([path])).toEqual({ code: 0, out: "Hello\n", err: "" });
  });

  it("prints the full result as JSON with --json", () => {
    const path = file("report2.docx", docx("Hello"));
    const result = run([path, "--json"]);
    expect(result.code).toBe(0);
    expect(JSON.parse(result.out)).toEqual({ text: "Hello", truncated: false, entryLimitReached: false, skippedEntries: [] });
  });

  it("prints nothing for a document with no text", () => {
    const path = file("empty.docx", buildZip([{ name: "word/document.xml", content: "<w:p/>" }]));
    expect(run([path])).toEqual({ code: 0, out: "", err: "" });
  });

  it("reads xlsx in workbook order", () => {
    const cell = (t: string): string => '<row><c t="inlineStr"><is><t>' + t + "</t></is></c></row>";
    const path = file(
      "book.xlsx",
      buildZip([
        { name: "xl/worksheets/sheet1.xml", content: cell("ONE") },
        { name: "xl/worksheets/sheet2.xml", content: cell("TWO") },
        { name: "xl/workbook.xml", content: '<workbook><sheets><sheet r:id="rId2"/><sheet r:id="rId1"/></sheets></workbook>' },
        { name: "xl/_rels/workbook.xml.rels", content: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>' },
      ]),
    );
    expect(run([path]).out).toBe("TWO\nONE\n");
  });

  it("warns about skipped parts", () => {
    const path = file(
      "dup.docx",
      buildZip([
        { name: "word/document.xml", content: "<w:p><w:r><w:t>A</w:t></w:r></w:p>" },
        { name: "word/document.xml", content: "<w:p><w:r><w:t>B</w:t></w:r></w:p>" },
      ]),
    );
    const result = run([path]);
    expect(result.code).toBe(0);
    expect(result.out).toBe("A\n");
    expect(result.err).toBe("warning: skipped word/document.xml: duplicate\n");
  });

  it("fails cleanly on a missing file, a directory and a non-document", () => {
    expect(run([join(dir, "missing.docx")])).toEqual({ code: 1, out: "", err: "extract: " + join(dir, "missing.docx") + ": no such file\n" });
    const d = join(dir, "folder.docx");
    mkdirSync(d);
    expect(run([d]).err).toContain("not a regular file");
    const junk = file("junk.docx", "not a zip");
    expect(run([junk])).toEqual({
      code: 1,
      out: "",
      err: "extract: " + junk + ": not a .docx, .xlsx or .pptx file (not a ZIP archive)\n",
    });
    const json = run([junk, "--json"]);
    expect(json.code).toBe(1);
    expect(JSON.parse(json.out)).toMatchObject({ emptyReason: "not-a-zip" });
  });

  it("fails on an encrypted Office file and on the wrong format", () => {
    const ole = file("locked.docx", Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]));
    expect(run([ole]).err).toContain("encrypted or a legacy Office file");
    const path = file("sheet-as-doc.docx", buildZip([{ name: "xl/worksheets/sheet1.xml", content: "<row/>" }]));
    expect(run([path]).err).toContain("no readable text parts for this format");
  });

  it("sanitizes hostile file names in error messages", () => {
    const result = run([join(dir, "\u001b[2Jevil.docx")]);
    expect(result.code).toBe(1);
    expect(result.err).not.toContain("\u001b");
    expect(result.err).toContain("\\u001b[2Jevil.docx");
  });

  it("warns when the central directory cannot be walked completely", () => {
    const zip = buildZip([
      { name: "word/other.xml", content: "x" },
      { name: "word/document.xml", content: "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>" },
    ]);
    const first = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
    const second = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]), first + 1);
    zip.writeUInt32LE(0, second);
    const result = run([file("partial-dir.docx", zip)]);
    expect(result.err).toContain("warning: the ZIP central directory could not be walked completely");
  });

  it("warns when a bad later header leaves the first text part readable", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>" },
      { name: "word/header1.xml", content: "<w:p><w:r><w:t>lost</w:t></w:r></w:p>" },
    ]);
    const first = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
    const second = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]), first + 1);
    zip.writeUInt32LE(0, second);
    const result = run([file("partial-kept.docx", zip)]);
    expect(result.out).toBe("Hello\n");
    expect(result.err).toContain("warning: the ZIP central directory could not be walked completely");
  });

  it("warns when the entry limit stops reading", () => {
    const slides = Array.from({ length: 1100 }, (_, i) => ({
      name: "ppt/slides/slide" + String(i + 1) + ".xml",
      content: "<a:p><a:r><a:t>s</a:t></a:r></a:p>",
    }));
    const result = run([file("many.pptx", buildZip(slides))]);
    expect(result.code).toBe(0);
    expect(result.err).toBe("warning: stopped at the limit on the number of parts read\n");
  });

  it("shows help and version, and reports usage errors with exit code 2", () => {
    expect(run(["--help"])).toMatchObject({ code: 0 });
    expect(run(["--help"]).out).toContain("Usage: tool extract <file>");
    expect(run(["--version"])).toEqual({ code: 0, out: "9.9.9\n", err: "" });
    const bad = run(["--bad\u001b"]);
    expect(bad.code).toBe(2);
    expect(bad.err).toContain("Usage: tool extract");
    expect(bad.err).not.toContain("\u001b");
  });

  it("supports --review with text and --json without altering default output", () => {
    const cleanPath = file("clean-rev.docx", docx("Hello"));
    const cleanRes = run([cleanPath, "--review"]);
    expect(cleanRes).toEqual({ code: 0, out: "Hello\n", err: "review: score 100, clean, 0 flags\n" });

    const jsonRes = run([cleanPath, "--json", "--review"]);
    expect(jsonRes.code).toBe(0);
    expect(jsonRes.err).toBe("");
    const parsed = JSON.parse(jsonRes.out) as { text: string; review?: { fidelityScore: number; tier: string } };
    expect(parsed.text).toBe("Hello");
    expect(parsed.review?.fidelityScore).toBe(100);
    expect(parsed.review?.tier).toBe("clean");
  });

  it("exits 3 on --fail-on-review when threshold is met and sanitizes sheet names in stderr summary", () => {
    const sheetWithFormula = buildZip([
      { name: "xl/worksheets/sheet1.xml", content: '<row r="1"><c r="A1"><f>1+1</f></c></row>' },
      {
        name: "xl/workbook.xml",
        content: '<workbook><sheets><sheet name="Bad\u001b[31m\u202eSheet" r:id="rId1"/></sheets></workbook>',
      },
      {
        name: "xl/_rels/workbook.xml.rels",
        content: '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
      },
    ]);
    const warnPath = file("warn-rev.xlsx", sheetWithFormula);
    const noFail = run([warnPath, "--review"]);
    expect(noFail.code).toBe(0);
    expect(noFail.err).toContain("review: score 88, review_recommended, 1 flag (formula_no_cached_value x1 [Bad\\u001b[31m\\u202eSheet])");
    expect(noFail.err).not.toContain("\u001b");
    expect(noFail.err).not.toContain("\u202e");

    expect(run([warnPath, "--fail-on-review"]).code).toBe(0);
    expect(run([warnPath, "--fail-on-review=review_recommended"]).code).toBe(3);

    const errSheet = buildZip([
      { name: "xl/worksheets/sheet1.xml", content: '<row r="1"><c r="A1" t="e"><v>#REF!</v></c></row>' },
    ]);
    const reqPath = file("req-rev.xlsx", errSheet);
    expect(run([reqPath, "--fail-on-review"]).code).toBe(3);
    expect(run([reqPath, "--fail-on-review=review_recommended"]).code).toBe(3);

    // Exit 1 takes precedence over exit 3 for unreadable files.
    const junk = file("junk-rev.docx", "not a zip");
    expect(run([junk, "--fail-on-review"]).code).toBe(1);
  });

  it("has a documented size limit", () => {
    expect(MAX_INPUT_BYTES).toBe(256 * 1024 * 1024);
  });
});

describe("cliMain", () => {
  const pkg = { name: "sovereign-ooxml-text-extract", version: "1.2.3" };
  const proc = realProcess();

  async function main(argv: string[]): Promise<{ code: number; out: string; err: string }> {
    const out: string[] = [];
    const err: string[] = [];
    const code = await cliMain(argv, pkg, { out: (t) => out.push(t), err: (t) => err.push(t) }, { proc });
    return { code, out: out.join(""), err: err.join("") };
  }

  it("dispatches feedback unchanged", async () => {
    const result = await main(["feedback", "--help"]);
    expect(result).toEqual({ code: 0, out: "", err: "" });
  });

  it("dispatches extract", async () => {
    const path = file("main.docx", docx("Main"));
    expect(await main(["extract", path])).toEqual({ code: 0, out: "Main\n", err: "" });
  });

  it("shows help for no command, --help, -h and help", async () => {
    for (const argv of [[], ["--help"], ["-h"], ["help"]]) {
      const result = await main(argv);
      expect(result.code).toBe(0);
      expect(result.out).toContain("extract <file>");
      expect(result.out).toContain("feedback");
    }
  });

  it("shows the version", async () => {
    expect(await main(["--version"])).toEqual({ code: 0, out: "1.2.3\n", err: "" });
    expect(await main(["-v"])).toEqual({ code: 0, out: "1.2.3\n", err: "" });
  });

  it("rejects an unknown command with exit code 2", async () => {
    const result = await main(["frobnicate"]);
    expect(result.code).toBe(2);
    expect(result.err).toContain("Usage:");
    expect(result.out).toBe("");
  });
});
