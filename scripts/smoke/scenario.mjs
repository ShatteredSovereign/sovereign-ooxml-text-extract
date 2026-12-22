/**
 * Smoke scenario for sovereign-ooxml-text-extract, run against the installed package.
 *
 * Reads real files written by python-docx, openpyxl and python-pptx
 * (`test/fixtures/`), then feeds it the inputs a public upload endpoint would
 * see: a zip bomb, an archive full of unclosed tags, thousands of parts,
 * random bytes, an empty file, a truncated download, a wrong format, and
 * every accepted byte container. Each must return promptly without throwing.
 */
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { deflateRawSync } from "node:zlib";
import { extractOoxml, extractOoxmlText } from "sovereign-ooxml-text-extract";

const fixtures = join(process.env.SMOKE_REPO_ROOT ?? "..", "test", "fixtures");
const fixture = (format) => readFileSync(join(fixtures, `sample.${format}`));

/** A minimal ZIP writer (no CRCs; the extractor does not check them). */
function zip(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const { name, content, deflate = true } of entries) {
    const nameBytes = Buffer.from(name);
    const plain = Buffer.isBuffer(content) ? content : Buffer.from(content);
    const data = deflate ? deflateRawSync(plain, { level: 9 }) : plain;
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(deflate ? 8 : 0, 8);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(plain.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(deflate ? 8 : 0, 10);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(plain.length, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt32LE(offset, 42);
    locals.push(local, nameBytes, data);
    centrals.push(central, nameBytes);
    offset += 30 + nameBytes.length + data.length;
  }
  const directory = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, directory, end]);
}

/** Run `fn`, fail if it takes longer than `ms`, and return its result. */
function within(ms, fn) {
  const start = performance.now();
  const result = fn();
  const elapsed = performance.now() - start;
  assert.ok(elapsed < ms, `took ${elapsed.toFixed(0)} ms (limit ${String(ms)} ms)`);
  return result;
}

const checks = [
  [
    "docx written by python-docx: paragraphs, split runs, entities, table cells",
    () => {
      const text = extractOoxmlText(fixture("docx"), "docx");
      assert.equal(text, "Quarterly summary\nRevenue grew 4 & 5 < 6, café.\nItem\nAmount\nHosting\n120");
    },
  ],
  [
    "xlsx written by openpyxl: shared strings, numbers, 11 sheets in numeric order",
    () => {
      const lines = extractOoxmlText(fixture("xlsx"), "xlsx").split("\n");
      assert.deepEqual(lines.slice(0, 2), ["Item\tAmount\tNote", "Hosting\t120.5\tpaid & settled\t"]);
      assert.deepEqual(lines.slice(2), Array.from({ length: 10 }, (_, i) => `sheet-${String(i + 2)}`));
    },
  ],
  [
    "xlsx with empty cells, a skipped row and a merged range keeps every column",
    () => {
      const text = extractOoxmlText(readFileSync(join(fixtures, "sparse.xlsx")), "xlsx");
      assert.equal(text, "left\t\tright\n\nrow3\n\nmerged\t\t\tafter-merge");
    },
  ],
  [
    "pptx written by python-pptx: slides in order, each followed by its notes",
    () => {
      const text = extractOoxmlText(fixture("pptx"), "pptx");
      assert.equal(
        text,
        "First slide\nBody line one\nBody line two\nfirst note\nSecond slide\nBody line one\nBody line two\nsecond note",
      );
    },
  ],
  [
    "Buffer, Uint8Array and a Uint8Array view at an offset all work",
    () => {
      const bytes = fixture("docx");
      const padded = new Uint8Array(bytes.length + 7);
      padded.set(bytes, 7);
      const expected = extractOoxmlText(bytes, "docx");
      assert.equal(extractOoxmlText(new Uint8Array(bytes), "docx"), expected);
      assert.equal(extractOoxmlText(padded.subarray(7), "docx"), expected);
    },
  ],
  [
    "maxOutputChars truncates and reports it",
    () => {
      const result = extractOoxml(fixture("docx"), "docx", { maxOutputChars: 9 });
      assert.deepEqual([result.text, result.truncated], ["Quarterly", true]);
    },
  ],
  [
    "docx with tracked changes and an XML comment reads as if the changes were accepted",
    () => {
      const text = extractOoxmlText(readFileSync(join(fixtures, "tracked.docx")), "docx");
      assert.equal(text, "Keep this. Added. The end.");
    },
  ],
  [
    "maxOutputChars never cuts an emoji in half",
    () => {
      const bytes = zip([{ name: "word/document.xml", content: "<w:p><w:r><w:t>ab\u{1f642}cd</w:t></w:r></w:p>" }]);
      const result = extractOoxml(bytes, "docx", { maxOutputChars: 3 });
      assert.deepEqual([result.text, result.truncated], ["ab", true]);
    },
  ],
  [
    "zip bomb (256 MiB inflating from a small file) is skipped, not inflated",
    () => {
      const bomb = zip([{ name: "word/document.xml", content: Buffer.alloc(256 * 1024 * 1024, 0x41) }]);
      assert.ok(bomb.length < 1024 * 1024, "bomb should be small");
      const result = within(2000, () => extractOoxml(bomb, "docx"));
      assert.deepEqual(result.skippedEntries, [{ name: "word/document.xml", reason: "size-limit" }]);
    },
  ],
  [
    "200,000 unclosed paragraphs, rows and shared strings finish quickly",
    () => {
      const n = 200_000;
      within(3000, () =>
        extractOoxml(zip([{ name: "word/document.xml", content: "<w:p><w:r><w:t>x</w:t></w:r>".repeat(n) }]), "docx"),
      );
      within(3000, () =>
        extractOoxml(
          zip([
            { name: "xl/sharedStrings.xml", content: "<sst>" + "<si><t>x</t>".repeat(n) },
            { name: "xl/worksheets/sheet1.xml", content: "<row>" + '<c t="s"><v>0</v>'.repeat(n) },
          ]),
          "xlsx",
        ),
      );
    },
  ],
  [
    "extractOoxmlText reports a partial result through onIncomplete",
    () => {
      const calls = [];
      const text = extractOoxmlText(fixture("pptx"), "pptx", { maxEntries: 2, onIncomplete: (r) => calls.push(r) });
      assert.equal(text, "First slide\nBody line one\nBody line two\nfirst note");
      assert.equal(calls.length, 1);
      assert.equal(calls[0].entryLimitReached, true);
    },
  ],
  [
    "5,000 slides: stops at maxEntries and says so",
    () => {
      const slides = Array.from({ length: 5000 }, (_, i) => ({
        name: `ppt/slides/slide${String(i + 1)}.xml`,
        content: `<a:p><a:r><a:t>s${String(i + 1)}</a:t></a:r></a:p>`,
      }));
      const result = within(2000, () => extractOoxml(zip(slides), "pptx"));
      assert.equal(result.entryLimitReached, true);
      assert.equal(result.text.split("\n").length, 1024);
    },
  ],
  [
    "random bytes, an empty file and a PDF header return empty text",
    () => {
      const random = Buffer.alloc(100_000);
      for (let i = 0; i < random.length; i++) random[i] = (i * 2654435761) >>> 24;
      for (const bytes of [random, Buffer.alloc(0), Buffer.from("%PDF-1.7\n")]) {
        assert.equal(extractOoxmlText(bytes, "docx"), "");
      }
    },
  ],
  [
    "a truncated download does not throw",
    () => {
      const bytes = fixture("docx");
      for (const cut of [10, 100, bytes.length >> 1, bytes.length - 22]) {
        assert.equal(typeof extractOoxmlText(bytes.subarray(0, cut), "docx"), "string");
      }
    },
  ],
  [
    "the wrong format returns empty text; an unknown format throws TypeError",
    () => {
      assert.equal(extractOoxmlText(fixture("xlsx"), "docx"), "");
      assert.throws(() => extractOoxmlText(fixture("docx"), "doc"), TypeError);
    },
  ],
];

let failed = 0;
for (const [name, fn] of checks) {
  try {
    fn();
    console.log(`ok   ${name}`);
  } catch (err) {
    failed++;
    console.log(`FAIL ${name}\n${String(err?.stack ?? err)}`);
  }
}
// The extract command, run from the installed copy through the package's bin entry.
const cliDir = mkdtempSync(join(tmpdir(), "ooxml-smoke-cli-"));
const bin = join(process.cwd(), "node_modules", "sovereign-ooxml-text-extract", "dist", "feedbackBin.js");
function cli(args) {
  try {
    const stdout = execFileSync(process.execPath, [bin, ...args], { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] });
    return { code: 0, stdout };
  } catch (err) {
    return { code: err.status, stdout: String(err.stdout ?? ""), stderr: String(err.stderr ?? "") };
  }
}
const cliChecks = [
  [
    "extract command prints the text of a real docx",
    () => {
      const result = cli(["extract", join(fixtures, "sample.docx")]);
      assert.equal(result.code, 0);
      assert.equal(result.stdout, "Quarterly summary\nRevenue grew 4 & 5 < 6, caf\u00e9.\nItem\nAmount\nHosting\n120\n");
    },
  ],
  [
    "extract --json prints the full result of a real xlsx",
    () => {
      const result = cli(["extract", join(fixtures, "sample.xlsx"), "--json"]);
      assert.equal(result.code, 0);
      const parsed = JSON.parse(result.stdout);
      assert.equal(parsed.text, extractOoxmlText(fixture("xlsx"), "xlsx"));
      assert.deepEqual(parsed.skippedEntries, []);
    },
  ],
  [
    "extract reads a real pptx",
    () => {
      const result = cli(["extract", join(fixtures, "sample.pptx")]);
      assert.equal(result.code, 0);
      assert.ok(result.stdout.startsWith("First slide\n"));
    },
  ],
  [
    "extract fails cleanly on a missing file and on a file that is not a document",
    () => {
      const missing = cli(["extract", join(cliDir, "missing.docx")]);
      assert.equal(missing.code, 1);
      assert.match(missing.stderr, /no such file/);
      const junk = join(cliDir, "junk.docx");
      writeFileSync(junk, "not a zip");
      const bad = cli(["extract", junk]);
      assert.equal(bad.code, 1);
      assert.match(bad.stderr, /not a ZIP archive/);
      assert.equal(cli(["extract"]).code, 2);
    },
  ],
  [
    "--version prints the installed version, and an unknown command exits 2",
    () => {
      const pkg = JSON.parse(readFileSync(join(process.cwd(), "node_modules", "sovereign-ooxml-text-extract", "package.json"), "utf8"));
      assert.equal(cli(["--version"]).stdout, pkg.version + "\n");
      assert.equal(cli(["frobnicate"]).code, 2);
    },
  ],
];
for (const [name, fn] of cliChecks) {
  try {
    fn();
    console.log(`ok   ${name}`);
  } catch (err) {
    failed++;
    console.log(`FAIL ${name}\n${String(err?.stack ?? err)}`);
  }
}
rmSync(cliDir, { recursive: true, force: true });
// The feedback command, run from the installed copy: it must print a pre-filled link and send nothing.
try {
  const bin = join(process.cwd(), "node_modules", "sovereign-ooxml-text-extract", "dist", "feedbackBin.js");
  const out = execFileSync(process.execPath, [bin, "feedback", "--bug", "--title", "Smoke", "--message", "Smoke test report", "--no-open"], {
    encoding: "utf8",
    stdio: ["ignore", "pipe", "pipe"],
  });
  assert.match(out, /https:\/\/github\.com\/ShatteredSovereign\/sovereign-ooxml-text-extract\/issues\/new\?template=bug_report\.yml&title=Smoke/);
  assert.match(out, /nothing has been sent/);
  console.log("ok   feedback command prints a pre-filled issue link");
} catch (err) {
  failed++;
  console.log(`FAIL feedback command\n${String(err?.stack ?? err)}`);
}
if (failed > 0) {
  console.error(`${String(failed)} smoke check(s) failed`);
  process.exit(1);
}
