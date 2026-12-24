/** Diagnostic cross-hint to sovereign-pdf-extract on PDF inputs: only on error paths, only on standard error. */
import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { PDF_HINT, withPdfHint } from "../src/crossHint.js";
import { runExtract } from "../src/extractCli.js";
import type { ExtractIo } from "../src/extractCli.js";
import { buildZip } from "./helpers/zip.js";

const PDF = Buffer.from("%PDF-1.4\n1 0 obj\n<< /Type /Catalog >>\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n");
const PNG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0]);
const docx = buildZip([{ name: "word/document.xml", content: "<w:p><w:r><w:t>hello</w:t></w:r></w:p>" }]);

let dir: string;
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "cross-hint-"));
});
afterAll(() => {
  rmSync(dir, { recursive: true, force: true });
});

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

describe("cross-hint helpers", () => {
  it("reads extensions case-insensitively from either path separator", () => {
    expect(withPdfHint("err", "a/b/Report.PDF")).toContain(PDF_HINT);
    expect(withPdfHint("err", "C:\\docs\\Report.Pdf")).toContain(PDF_HINT);
    expect(withPdfHint("err", ".pdf")).toBe("err");
    expect(withPdfHint("err", "noext")).toBe("err");
    expect(withPdfHint("err", "x.PDF")).toContain(PDF_HINT);
    expect(withPdfHint("err", "x.pdf.txt")).toBe("err");
  });

  it("finds the PDF header only within the first 1024 bytes", () => {
    expect(withPdfHint("err", "blob", PDF)).toContain(PDF_HINT);
    expect(withPdfHint("err", "blob", Buffer.concat([Buffer.alloc(1000, 0x20), PDF]))).toContain(PDF_HINT);
    expect(withPdfHint("err", "blob", Buffer.concat([Buffer.alloc(2000, 0x20), PDF]))).toBe("err");
    expect(withPdfHint("err", "blob", PNG)).toBe("err");
    expect(withPdfHint("err", "blob", new Uint8Array())).toBe("err");
    const view = new Uint8Array(Buffer.concat([Buffer.from("xx"), PDF])).subarray(2);
    expect(withPdfHint("err", "blob", view)).toContain(PDF_HINT);
  });

  it("appends the neutral hint only for PDF inputs, with no em dash", () => {
    expect(withPdfHint("bad", "a.pdf")).toBe("bad " + PDF_HINT);
    expect(withPdfHint("bad", "a.bin", PDF)).toBe("bad " + PDF_HINT);
    expect(withPdfHint("bad", "a.png", PNG)).toBe("bad");
    expect(withPdfHint("bad", "a.bin")).toBe("bad");
    expect(PDF_HINT).toBe("For PDF files, see sovereign-pdf-extract (https://github.com/ShatteredSovereign/sovereign-pdf-extract).");
    expect(PDF_HINT).not.toContain("\u2014");
  });
});

describe("extract command: PDF cross-hint", () => {
  it.each([["report.pdf"], ["report.PDF"], ["dir/Report.Pdf"]])("points a %s usage error to sovereign-pdf-extract on stderr", (name) => {
    const r = run([name]);
    expect(r.code).toBe(2);
    expect(r.out).toBe("");
    expect(r.err.startsWith("Cannot tell the format from the file name. Use --format docx, xlsx or pptx. " + PDF_HINT + "\n")).toBe(true);
  });

  it.each([["photo.png"], ["notes.txt"], ["noext"], ["a.bin"]])("does not add the hint for %s", (name) => {
    const r = run([name]);
    expect(r.code).toBe(2);
    expect(r.err).not.toContain("sovereign-pdf-extract");
  });

  it("finds the file name after a -- separator", () => {
    const r = run(["--", "report.pdf"]);
    expect(r.code).toBe(2);
    expect(r.err).toContain(PDF_HINT);
    expect(run(["--", "photo.png"]).err).not.toContain("sovereign-pdf-extract");
  });

  it("does not add the hint to other usage errors, even when the file is a PDF", () => {
    expect(run(["a.pdf", "--bogus"]).err).not.toContain("sovereign-pdf-extract");
    expect(run(["a.pdf", "b.pdf"]).err).not.toContain("sovereign-pdf-extract");
    expect(run(["a.pdf", "--format", "pdf"]).err).not.toContain("sovereign-pdf-extract");
  });

  it("points a PDF read as an Office format to sovereign-pdf-extract, by content when the name does not say PDF", () => {
    const renamed = file("renamed.bin", PDF);
    const r = run([renamed, "--format", "docx"]);
    expect(r.code).toBe(1);
    expect(r.out).toBe("");
    expect(r.err).toBe("extract: " + renamed + ": not a .docx, .xlsx or .pptx file (not a ZIP archive) " + PDF_HINT + "\n");
  });

  it("points a .pdf file whose content is not a PDF header to sovereign-pdf-extract too", () => {
    const named = file("broken.pdf", "not really anything");
    const r = run([named, "--format", "docx"]);
    expect(r.code).toBe(1);
    expect(r.err).toContain(PDF_HINT);
  });

  it("keeps JSON on stdout unchanged and puts the hint only on stderr", () => {
    const renamed = file("renamed-json.bin", PDF);
    const r = run([renamed, "--format", "docx", "--json"]);
    expect(r.code).toBe(1);
    expect(JSON.parse(r.out)).toMatchObject({ text: "", emptyReason: "not-a-zip" });
    expect(r.out).not.toContain("sovereign-pdf-extract");
    expect(r.err).toContain(PDF_HINT);
  });

  it("does not add the hint for other unsupported content such as a PNG", () => {
    const png = file("image.png", PNG);
    const r = run([png, "--format", "docx"]);
    expect(r.code).toBe(1);
    expect(r.err).toBe("extract: " + png + ": not a .docx, .xlsx or .pptx file (not a ZIP archive)\n");
  });

  it("never prints the hint on successful runs", () => {
    const ok = file("fine.docx", docx);
    for (const args of [[ok], [ok, "--json"], ["--help"]]) {
      const r = run(args);
      expect(r.code).toBe(0);
      expect(r.out + r.err).not.toContain("sovereign-pdf-extract");
    }
  });

  it("does not hint when the file is missing or unreadable", () => {
    const r = run([join(dir, "missing.pdf"), "--format", "docx"]);
    expect(r.code).toBe(1);
    expect(r.err).not.toContain("sovereign-pdf-extract");
  });
});

describe("installed command line: PDF cross-hint", () => {
  const bin = fileURLToPath(new URL("../dist/feedbackBin.js", import.meta.url));

  it("writes the hint to stderr only, for PDFs only", () => {
    const pdf = file("cli.pdf", PDF);
    const png = file("cli.png", PNG);
    const a = spawnSync(process.execPath, [bin, "extract", pdf], { encoding: "utf8" });
    expect(a.status).toBe(2);
    expect(a.stdout).toBe("");
    expect(a.stderr).toContain(PDF_HINT);
    const b = spawnSync(process.execPath, [bin, "extract", png, "--format", "docx", "--json"], { encoding: "utf8" });
    expect(b.status).toBe(1);
    expect(b.stdout + b.stderr).not.toContain("sovereign-pdf-extract");
  });
});
