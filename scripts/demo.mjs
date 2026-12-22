#!/usr/bin/env node
/**
 * Terminal demo: real extraction on synthetic Office files, then hostile files, with default limits.
 * Everything printed is measured live from the built package (dist/). Nothing is scripted or faked.
 *
 * Run:  npm run build && node scripts/demo.mjs
 * GIF:  node scripts/demo.mjs | python3 scripts/render-demo-gif.py docs/demo.gif   (needs Pillow)
 */
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { buildDocx, buildPptx, buildXlsx, W, zip } from "./lib/fixtures.mjs";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const dist = join(root, "dist", "index.js");
if (!existsSync(dist)) {
  console.error("dist/index.js not found. Run npm run build first.");
  process.exit(1);
}
const { extractOoxml } = await import(dist);
const pkg = JSON.parse(readFileSync(join(root, "package.json"), "utf8"));
const MiB = 1024 * 1024;

const pad = (s, n) => String(s).padEnd(n);
const kib = (n) => (n / 1024).toFixed(1) + " KiB";
/** Run one extraction and return the result with its wall time in milliseconds. */
function timed(bytes, format, options = {}) {
  const t0 = performance.now();
  const result = extractOoxml(bytes, format, options);
  return { result, ms: performance.now() - t0 };
}
const ms = (n) => (n < 10 ? n.toFixed(1) : Math.round(n).toLocaleString("en-US")) + " ms";
const wrap = (body) => '<?xml version="1.0"?><w:document ' + W + "><w:body>" + body + "</w:body></w:document>";

console.log("$ node scripts/demo.mjs");
console.log(pkg.name + " " + pkg.version + "   no runtime dependencies\n");

console.log("Extract text from synthetic files (built in code, nothing real)");
const docx = buildDocx(20 * 1024, 11);
const xlsx = buildXlsx(20 * 1024, 12);
const pptx = buildPptx(20 * 1024, 13);
const rows = [
  ["docx", "tables, tracked changes, footnotes", docx],
  ["xlsx", "shared + inline strings, formulas", xlsx],
  ["pptx", "slides + speaker notes", pptx],
];
let docxText = "";
for (const [format, what, fx] of rows) {
  const { result, ms: t } = timed(fx.buffer, format);
  if (format === "docx") docxText = result.text;
  const lines = result.text.split("\n").filter(Boolean);
  const exact = lines.length === fx.expected.filter(Boolean).length && lines.every((l, i) => l === fx.expected.filter(Boolean)[i]);
  console.log("  ." + pad(format, 6) + pad(what, 36) + pad(kib(fx.buffer.length), 10) + pad(lines.length + " lines", 11) + pad(ms(t), 9) + (exact ? "exact match" : "MISMATCH"));
}
console.log("\n  docx text, first 2 lines:");
for (const line of docxText.split("\n").slice(0, 2)) console.log("    " + line.slice(0, 76));

console.log("\nHostile files, default limits");
const work = mkdtempSync(join(tmpdir(), "ooxml-demo-"));
const slipNames = ["../../../../" + work.replace(/^\//, "") + "/pwned.txt", "..\\..\\pwned.txt", "/" + work.replace(/^\//, "") + "/pwned.txt"];
const spaces = Buffer.alloc(256 * MiB, 0x20);
const bombXml = Buffer.concat([Buffer.from(wrap("<w:p><w:r><w:t>")), spaces, Buffer.from("</w:t></w:r></w:p>")]);
const bomb = zip([{ name: "word/document.xml", data: bombXml }]);
const lying = zip([{ name: "word/document.xml", data: bombXml, declaredSize: 100 }]);
const slip = zip([
  ...slipNames.map((name) => ({ name, data: "pwned" })),
  { name: "../word/document.xml", data: wrap("<w:p><w:r><w:t>SLIPCANARY</w:t></w:r></w:p>") },
  { name: "word/document.xml", data: wrap("<w:p><w:r><w:t>LEGITIMATE</w:t></w:r></w:p>") },
]);
const xxe = zip([{ name: "word/document.xml", data: '<?xml version="1.0"?><!DOCTYPE d [<!ENTITY x SYSTEM "file:///etc/passwd">]>' + wrap("<w:p><w:r><w:t>before &x; after</w:t></w:r></w:p>") }]);
let decl = '<!ENTITY l0 "lol">';
for (let i = 1; i <= 9; i++) decl += "<!ENTITY l" + i + ' "' + ("&l" + (i - 1) + ";").repeat(10) + '">';
const laughs = zip([{ name: "word/document.xml", data: "<!DOCTYPE d [" + decl + "]>" + wrap("<w:p><w:r><w:t>&l9;</w:t></w:r></w:p>") }]);
const flipped = Buffer.from(docx.buffer);
for (let i = 0; i < 40; i++) flipped[100 + ((i * 193) % 2000)] ^= 0xff;
const random = Buffer.alloc(MiB);
for (let i = 0; i < random.length; i++) random[i] = (i * 2654435761) >>> 24;
const tags = zip([{ name: "word/document.xml", data: "<w:document><w:body><w:p><w:r><w:t>kept</w:t></w:r></w:p>" + '<w:p a="'.repeat(400000) }]);

const baselineFile = join(root, "docs", "benchmarks", "2026-12-21-ooxml-benchmark", "baseline-v0.1.5.json");
let before = null;
if (existsSync(baselineFile)) before = JSON.parse(readFileSync(baselineFile, "utf8")).hostile.find((h) => h.id === "quadratic-start-tags")?.ms ?? null;

const cases = [
  ["zip bomb: 256 MiB in " + Math.round(bomb.length / 1024) + " KiB", bomb, "docx", (r) => "skipped " + r.skippedEntries.map((s) => s.reason).join(",")],
  ["zip bomb, header says 100 bytes", lying, "docx", (r) => "skipped " + r.skippedEntries.map((s) => s.reason).join(",")],
  ["zip-slip names (../  ..\\  /abs)", slip, "docx", (r) => {
    const written = readdirSync(work).length;
    return written + " files written, read " + JSON.stringify(r.text) + ", ignored " + (r.text.includes("SLIPCANARY") ? "NO" : "../word/document.xml");
  }],
  ["XXE: SYSTEM file:///etc/passwd", xxe, "docx", (r) => "text " + JSON.stringify(r.text) + (r.text.includes("root:") ? " LEAK" : " (inert)")],
  ["billion laughs, 10^10 expansion", laughs, "docx", (r) => r.text.length + " chars out"],
  ["40 bytes flipped in a deflate stream", flipped, "docx", (r) => "skipped " + r.skippedEntries.map((s) => s.reason).join(",") + ", no throw"],
  ["1 MiB of random bytes", random, "docx", (r) => "empty, reason " + r.emptyReason],
  ["400,000 unterminated start tags", tags, "docx", (r, t) => "text " + JSON.stringify(r.text) + (before ? ", " + ms(t) + " (was " + ms(before) + " in 0.1.5)" : "")],
];
for (const [name, bytes, format, describe] of cases) {
  const { result, ms: t } = timed(bytes, format);
  console.log("  " + pad(name, 38) + describe(result, t) + (name.includes("unterminated") ? "" : "  " + ms(t)));
}
rmSync(work, { recursive: true, force: true });
console.log("\nAll of the above ran against dist/ with default options.");
