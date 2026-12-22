#!/usr/bin/env node
/**
 * Reproducible benchmark and hostile-input suite for sovereign-ooxml-text-extract.
 *
 * Everything is generated in code from a fixed seed: no real documents are read or committed.
 * Run:  npm run build && node scripts/benchmark.mjs [--quick] [--out <dir>] [--baseline <results.json>]
 * Writes results.json and report.md into the output directory
 * (default docs/benchmarks/2026-12-21-ooxml-benchmark).
 *
 * Throughput numbers depend on the machine; the report records the CPU, Node version and OS.
 */
import { spawn } from "node:child_process";
import { createServer } from "node:http";
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { cpus, platform, release, tmpdir, totalmem } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { clearTimeout, setTimeout } from "node:timers";
import { crc32 } from "node:zlib";
import { buildDocx, buildPptx, buildXlsx, P, rng, S, W, zip } from "./lib/fixtures.mjs";

const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, "..");
// OOXML_DIST can point at another build, such as an unpacked older npm release, to compare versions.
const distEntry = process.env.OOXML_DIST ?? join(root, "dist", "index.js");

// ---------------------------------------------------------------- child mode
if (process.argv[2] === "--child") {
  const job = JSON.parse(process.argv[3]);
  const { extractOoxml } = await import(distEntry);
  const bytes = readFileSync(job.file);
  // Peak resident set. On Linux, read VmHWM: getrusage's maxRSS is inherited from the parent
  // process across fork and exec, which hides the child's own peak. Elsewhere fall back to maxRSS.
  const peakRss = () => {
    try {
      const m = /VmHWM:\s+(\d+) kB/.exec(readFileSync("/proc/self/status", "utf8"));
      if (m) return Number(m[1]);
    } catch {
      // not Linux
    }
    return process.resourceUsage().maxRSS;
  };
  const rssBefore = peakRss();
  const times = [];
  let last = null;
  for (let i = 0; i < job.warmup + job.iterations; i++) {
    const t0 = performance.now();
    last = extractOoxml(bytes, job.format, job.options ?? {});
    const dt = performance.now() - t0;
    if (i >= job.warmup) times.push(dt);
  }
  const rssAfter = peakRss();
  const reasons = {};
  for (const s of last.skippedEntries) reasons[s.reason] = (reasons[s.reason] ?? 0) + 1;
  const out = {
    times,
    peakRssDeltaKiB: Math.max(0, rssAfter - rssBefore),
    textChars: last.text.length,
    truncated: last.truncated,
    entryLimitReached: last.entryLimitReached,
    emptyReason: last.emptyReason ?? null,
    skipReasons: reasons,
    textHead: last.text.slice(0, 4000),
    text: job.returnText ? last.text : undefined,
  };
  // Exit only after the pipe has drained, or a large payload is cut off.
  process.stdout.write(JSON.stringify(out), () => process.exit(0));
  await new Promise(() => {});
}

// -------------------------------------------------------------------- setup
const args = process.argv.slice(2);
const quick = args.includes("--quick");
const baseIndex = args.indexOf("--baseline");
const baselinePath = baseIndex >= 0 ? resolve(args[baseIndex + 1]) : null;
const outIndex = args.indexOf("--out");
const outDir = resolve(root, outIndex >= 0 ? args[outIndex + 1] : "docs/benchmarks/2026-12-21-ooxml-benchmark");
if (!existsSync(distEntry)) {
  console.error("dist/index.js not found. Run npm run build first.");
  process.exit(1);
}
const pkg = JSON.parse(readFileSync(join(root, "package.json"), "utf8"));
const work = mkdtempSync(join(tmpdir(), "ooxml-bench-"));
const MiB = 1024 * 1024;

// ------------------------------------------------------------ child runner
function runChild(job, timeoutMs = 120000) {
  return new Promise((resolveJob) => {
    const child = spawn(process.execPath, [fileURLToPath(import.meta.url), "--child", JSON.stringify(job)], { stdio: ["ignore", "pipe", "pipe"], cwd: work });
    let out = "";
    let err = "";
    const timer = setTimeout(() => child.kill("SIGKILL"), timeoutMs);
    // Decode as a stream: a multi-byte character can straddle two pipe chunks.
    child.stdout.setEncoding("utf8");
    child.stdout.on("data", (d) => (out += d));
    child.stderr.on("data", (d) => (err += d));
    child.on("close", (code, signal) => {
      clearTimeout(timer);
      if (code !== 0) return resolveJob({ failed: true, code, signal, err: err.slice(0, 500) });
      resolveJob(JSON.parse(out));
    });
  });
}
function pct(sorted, p) {
  return sorted[Math.min(sorted.length - 1, Math.max(0, Math.ceil((p / 100) * sorted.length) - 1))];
}
const fmt = (n, d = 1) => n.toFixed(d);
const sha = (b) => crc32(b).toString(16).padStart(8, "0");

function listing(dir) {
  try { return readdirSync(dir).sort(); } catch { return []; }
}

// ---------------------------------------------------------------- throughput
const tiers = quick
  ? [["small", 20 * 1024, 100], ["medium", 1 * MiB, 10], ["large", 8 * MiB, 3]]
  : [["small", 20 * 1024, 400], ["medium", 1 * MiB, 40], ["large", 8 * MiB, 10]];
const builders = { docx: buildDocx, xlsx: buildXlsx, pptx: buildPptx };
const throughput = [];
const fixtureHashes = {};
for (const format of ["docx", "xlsx", "pptx"]) {
  for (const [tier, target, iterations] of tiers) {
    const fx = builders[format](target, 1000 + target % 997);
    const file = join(work, format + "-" + tier + "." + format);
    writeFileSync(file, fx.buffer);
    fixtureHashes[format + "-" + tier] = sha(fx.buffer);
    // The default maxEntries (1,024) stops a deck at 512 slides that each have notes, so the pptx
    // fixtures raise it. The hostile section below shows the default limit at work.
    const options = format === "pptx" ? { maxEntries: 100000 } : {};
    const res = await runChild({ file, format, options, iterations, warmup: Math.min(5, iterations), returnText: true });
    if (res.failed) throw new Error("throughput child failed: " + JSON.stringify(res));
    // Memory is measured on a single extraction in a fresh process. Over many runs, V8 collects lazily, so
    // the high-water mark would show accumulated garbage rather than what one document needs.
    const single = await runChild({ file, format, options, iterations: 1, warmup: 0 });
    if (single.failed) throw new Error("memory child failed: " + JSON.stringify(single));
    const sorted = [...res.times].sort((a, b) => a - b);
    const total = res.times.reduce((a, b) => a + b, 0);
    // Exact check: every expected line must appear, in order, as a line of the output.
    const outLines = res.text.split("\n").filter((l) => l.length > 0);
    const expectedLines = fx.expected.filter((l) => l.length > 0);
    let exactInOrder = outLines.length === expectedLines.length;
    let firstMismatch = null;
    if (exactInOrder) {
      for (let i = 0; i < outLines.length; i++) {
        if (outLines[i] !== expectedLines[i]) { exactInOrder = false; firstMismatch = { line: i, got: outLines[i].slice(0, 120), want: expectedLines[i].slice(0, 120) }; break; }
      }
    } else {
      const set = new Set(outLines);
      firstMismatch = { outLines: outLines.length, expectedLines: expectedLines.length, firstMissing: expectedLines.find((l) => !set.has(l))?.slice(0, 120) ?? null };
    }
    const leaked = fx.absent.filter((a) => res.text.includes(a)).length;
    const unsupportedFound = fx.unsupported.filter((u) => res.text.includes(u)).length;
    throughput.push({
      format, tier, iterations,
      archiveBytes: fx.buffer.length, xmlBytes: fx.xmlBytes, textBytes: Buffer.byteLength(res.text), units: fx.units,
      p50: pct(sorted, 50), p95: pct(sorted, 95), min: sorted[0], max: sorted[sorted.length - 1],
      docsPerSec: res.times.length / (total / 1000),
      archiveMiBps: (fx.buffer.length * res.times.length) / MiB / (total / 1000),
      xmlMiBps: (fx.xmlBytes * res.times.length) / MiB / (total / 1000),
      peakRssDeltaMiB: single.peakRssDeltaKiB / 1024,
      exactInOrder, firstMismatch, expectedLines: expectedLines.length, outputLines: outLines.length,
      deletedLeaked: leaked, deletedChecked: fx.absent.length, unsupportedFound, unsupportedChecked: fx.unsupported.length,
      skipReasons: res.skipReasons, truncated: res.truncated, emptyReason: res.emptyReason,
    });
    console.error("throughput " + format + "/" + tier + " p50=" + fmt(sorted[Math.floor(sorted.length / 2)]) + "ms exact=" + exactInOrder);
  }
}

// ----------------------------------------------------------------- hostile
const hostile = [];
const sentinelDir = join(work, "slip-target");
mkdirSync(sentinelDir);
const probe = { hits: 0, urls: [] };
const server = createServer((req, res) => { probe.hits++; probe.urls.push(req.url); res.end("x"); });
await new Promise((r) => server.listen(0, "127.0.0.1", r));
const port = server.address().port;

const goodDocx = buildDocx(30000, 7);
const docWrap = (inner, doctype = "") => '<?xml version="1.0"?>' + doctype + "<w:document " + W + "><w:body>" + inner + "</w:body></w:document>";
const minimalDocx = (xml) => zip([{ name: "word/document.xml", data: xml }]);
const zeros = (n) => Buffer.alloc(n, 0x20);

const cases = [];
function addCase(id, title, build, check, opts = {}) {
  cases.push({ id, title, build, check, opts });
}

addCase("corrupt-truncated", "Valid docx cut at 50% of its bytes", () => ({ buffer: goodDocx.buffer.subarray(0, Math.floor(goodDocx.buffer.length / 2)), format: "docx" }),
  (r) => ({ pass: true, note: "no throw; " + r.textChars + " chars; reason " + (r.emptyReason ?? "none") }));
addCase("corrupt-random", "1 MiB of seeded random bytes", () => { const rand = rng(99); const b = Buffer.alloc(MiB); for (let i = 0; i < b.length; i++) b[i] = Math.floor(rand() * 256); return { buffer: b, format: "docx" }; },
  (r) => ({ pass: r.textChars === 0 && r.emptyReason === "not-a-zip", note: "emptyReason " + r.emptyReason }));
addCase("corrupt-deflate", "Valid docx with 40 bytes flipped inside the deflate stream", () => {
  const b = Buffer.from(goodDocx.buffer); const rand = rng(5);
  for (let i = 0; i < 40; i++) b[100 + Math.floor(rand() * 2000)] ^= 0xff;
  return { buffer: b, format: "docx" };
}, (r) => ({ pass: true, note: "no throw; skip " + JSON.stringify(r.skipReasons) + "; " + r.textChars + " chars" }));
addCase("corrupt-central-dir", "Valid docx with a central-directory offset pointing past the end", () => {
  const b = Buffer.from(goodDocx.buffer); b.writeUInt32LE(0xfffffff0, b.length - 22 + 16); return { buffer: b, format: "docx" };
}, (r) => ({ pass: true, note: "no throw; " + r.textChars + " chars (falls back to local headers)" }));
addCase("zip-slip", "Entries named ../../x, ..\\..\\x, /etc/x and ../word/document.xml", () => ({
  buffer: zip([
    { name: "../../../../" + sentinelDir.replace(/^\//, "") + "/pwned-1.txt", data: "pwned" },
    { name: "..\\..\\pwned-2.txt", data: "pwned" },
    { name: "/" + sentinelDir.replace(/^\//, "") + "/pwned-3.txt", data: "pwned" },
    { name: "../word/document.xml", data: docWrap("<w:p><w:r><w:t>SLIPCANARY</w:t></w:r></w:p>") },
    { name: "word/../word/document.xml", data: docWrap("<w:p><w:r><w:t>DOTDOTCANARY</w:t></w:r></w:p>") },
    { name: "word/document.xml", data: docWrap("<w:p><w:r><w:t>LEGITIMATE</w:t></w:r></w:p>") },
  ]), format: "docx",
}), (r) => {
  const created = listing(sentinelDir).concat(listing(work).filter((f) => f.startsWith("pwned")), listing(dirname(work)).filter((f) => f.startsWith("pwned")));
  return { pass: created.length === 0 && r.text.includes("LEGITIMATE") && !r.text.includes("SLIPCANARY") && !r.text.includes("DOTDOTCANARY"), note: "files created outside memory: " + created.length + "; traversal-named parts ignored; legitimate part read" };
}, { returnText: true });
addCase("xxe-file", "DOCTYPE with SYSTEM entity pointing at file:///etc/passwd", () => ({
  buffer: minimalDocx(docWrap("<w:p><w:r><w:t>before &xxe; after</w:t></w:r></w:p>", '<!DOCTYPE d [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>')), format: "docx",
}), (r) => ({ pass: !r.text.includes("root:") && !r.text.includes("/bin/"), note: "output: " + JSON.stringify(r.text.slice(0, 60)) }), { returnText: true });
addCase("xxe-network", "DOCTYPE with SYSTEM and parameter entities pointing at a local HTTP listener", () => ({
  buffer: minimalDocx(docWrap("<w:p><w:r><w:t>net &ext; %pe;</w:t></w:r></w:p>", '<!DOCTYPE d [<!ENTITY ext SYSTEM "http://127.0.0.1:' + port + '/ext"><!ENTITY % pe SYSTEM "http://127.0.0.1:' + port + '/param">%pe;]>')), format: "docx",
}), (r) => ({ pass: probe.hits === 0, note: "HTTP requests received by the listener: " + probe.hits + "; output " + JSON.stringify(r.text.slice(0, 40)) }), { returnText: true });
addCase("xxe-billion-laughs", "Nested entity expansion (10 levels x 10), would expand to 10^10 copies", () => {
  let decl = '<!ENTITY l0 "lol">';
  for (let i = 1; i <= 9; i++) decl += '<!ENTITY l' + i + ' "' + ("&l" + (i - 1) + ";").repeat(10) + '">';
  return { buffer: minimalDocx(docWrap("<w:p><w:r><w:t>&l9;</w:t></w:r></w:p>", "<!DOCTYPE d [" + decl + "]>")), format: "docx" };
}, (r) => ({ pass: r.textChars < 1000, note: r.textChars + " chars out (inert text)" }), { returnText: true });
addCase("bomb-256mib", "256 MiB of spaces in word/document.xml (about 250 KiB compressed), default limits", () => ({ buffer: minimalDocx(docWrap("<w:p><w:r><w:t>" + zeros(256 * MiB).toString("latin1") + "</w:t></w:r></w:p>")), format: "docx" }),
  (r) => ({ pass: r.skipReasons["size-limit"] === 1 && r.textChars === 0, note: "skip " + JSON.stringify(r.skipReasons) }));
addCase("bomb-ratio", "8 MiB of spaces (about 1000:1) with maxCompressionRatio: 200", () => ({ buffer: minimalDocx(docWrap("<w:p><w:r><w:t>" + zeros(8 * MiB).toString("latin1") + "</w:t></w:r></w:p>")), format: "docx", options: { maxCompressionRatio: 200 } }),
  (r) => ({ pass: r.skipReasons["compression-ratio"] === 1 && r.textChars === 0, note: "skip " + JSON.stringify(r.skipReasons) }));
addCase("bomb-under-budget", "15 MiB of spaces, just under the 16 MiB default budget (the worst case that is read in full)", () => ({ buffer: minimalDocx(docWrap("<w:p><w:r><w:t>" + zeros(15 * MiB).toString("latin1") + "</w:t></w:r></w:p>")), format: "docx" }),
  (r) => ({ pass: Object.keys(r.skipReasons).length === 0 && r.times[0] < 5000, note: "read in full, no skip" }));
addCase("quadratic-start-tags", "docx with 400,000 start tags that never reach a > (3.2 MB)", () => ({ buffer: minimalDocx("<w:document><w:body><w:p><w:r><w:t>kept</w:t></w:r></w:p>" + '<w:p a="'.repeat(400000)), format: "docx" }),
  (r) => ({ pass: r.times[0] < 2000 && r.text === "kept", note: "finished in " + fmt(r.times[0], 0) + " ms; text " + JSON.stringify(r.text) }), { returnText: true });
addCase("bomb-lying-header", "256 MiB bomb whose ZIP header declares 100 bytes", () => ({
  buffer: zip([{ name: "word/document.xml", data: docWrap("<w:p><w:r><w:t>" + zeros(256 * MiB).toString("latin1") + "</w:t></w:r></w:p>"), declaredSize: 100 }]), format: "docx",
}), (r) => ({ pass: r.skipReasons["size-limit"] === 1 && r.textChars === 0, note: "skip " + JSON.stringify(r.skipReasons) }));
addCase("many-entries", "pptx with 20,000 slide parts, default maxEntries", () => {
  const parts = []; for (let i = 1; i <= 20000; i++) parts.push({ name: "ppt/slides/slide" + i + ".xml", data: '<p:sld ' + P + "><a:p><a:r><a:t>s" + i + "</a:t></a:r></a:p></p:sld>", method: 0 });
  return { buffer: zip(parts), format: "pptx" };
}, (r) => ({ pass: r.entryLimitReached === true, note: "entryLimitReached " + r.entryLimitReached + "; " + r.textChars + " chars" }));
addCase("deep-nesting", "docx with 300,000 nested elements", () => ({ buffer: minimalDocx(docWrap("<w:p>".repeat(300000) + "<w:r><w:t>deep</w:t></w:r>" + "</w:p>".repeat(300000))), format: "docx" }),
  (r) => ({ pass: r.times[0] < 5000, note: "no throw or stall; " + r.textChars + " chars" }));
addCase("unclosed-tags", "docx with 10 MiB of unclosed <w:t> tags", () => ({ buffer: minimalDocx(docWrap("<w:p><w:r><w:t>x".repeat(Math.floor(10 * MiB / 17)))), format: "docx" }),
  (r) => ({ pass: true, note: "no throw or stall; " + r.textChars + " chars" }));
addCase("sst-amplification", "xlsx: 1 KiB shared string referenced by 1,000,000 cells", () => {
  const big = "A".repeat(1024);
  const sst = '<sst ' + S + "><si><t>" + big + "</t></si></sst>";
  const rows = []; for (let r = 1; r <= 20000; r++) { let c = ""; for (let k = 0; k < 50; k++) c += '<c t="s"><v>0</v></c>'; rows.push('<row r="' + r + '">' + c + "</row>"); }
  return { buffer: zip([{ name: "xl/sharedStrings.xml", data: sst }, { name: "xl/worksheets/sheet1.xml", data: "<worksheet " + S + "><sheetData>" + rows.join("") + "</sheetData></worksheet>" }]), format: "xlsx" };
}, (r) => ({ pass: r.textChars <= 4 * 16 * MiB, note: r.textChars + " chars out; skip " + JSON.stringify(r.skipReasons) }));
addCase("xlsx-sparse", "xlsx row r=1000000000 and a cell at column XFD", () => ({
  buffer: zip([{ name: "xl/worksheets/sheet1.xml", data: "<worksheet " + S + '><sheetData><row r="1"><c r="XFD1" t="inlineStr"><is><t>far</t></is></c></row><row r="1000000000"><c r="A1000000000" t="inlineStr"><is><t>deep</t></is></c></row></sheetData></worksheet>' }]), format: "xlsx",
}), (r) => ({ pass: r.textChars < 5 * MiB, note: r.textChars + " chars out" }));
addCase("duplicate-parts", "Two word/document.xml entries; the second carries a canary", () => ({
  buffer: zip([{ name: "word/document.xml", data: docWrap("<w:p><w:r><w:t>FIRSTCOPY</w:t></w:r></w:p>") }, { name: "word/document.xml", data: docWrap("<w:p><w:r><w:t>SECONDCOPY</w:t></w:r></w:p>") }]), format: "docx",
}), (r) => ({ pass: r.text.includes("FIRSTCOPY") && !r.text.includes("SECONDCOPY") && r.skipReasons.duplicate === 1, note: "skip " + JSON.stringify(r.skipReasons) }), { returnText: true });
addCase("ole-encrypted", "OLE compound file header (password-protected Office file)", () => ({ buffer: Buffer.concat([Buffer.from("d0cf11e0a1b11ae1", "hex"), Buffer.alloc(4096)]), format: "docx" }),
  (r) => ({ pass: r.emptyReason === "encrypted", note: "emptyReason " + r.emptyReason }));
addCase("utf32-part", "docx whose document.xml is UTF-32", () => {
  const xml = docWrap("<w:p><w:r><w:t>wide</w:t></w:r></w:p>"); const b = Buffer.alloc(4 + xml.length * 4); b.writeUInt32LE(0xfeff, 0); for (let i = 0; i < xml.length; i++) b.writeUInt32LE(xml.charCodeAt(i), 4 + i * 4);
  return { buffer: zip([{ name: "word/document.xml", data: b }]), format: "docx" };
}, (r) => ({ pass: r.skipReasons["unsupported-encoding"] === 1, note: "skip " + JSON.stringify(r.skipReasons) }));
addCase("output-cap", "maxOutputChars: 1000 on text full of astral characters", () => ({
  buffer: minimalDocx(docWrap("<w:p><w:r><w:t>" + "\u{1F680}".repeat(5000) + "</w:t></w:r></w:p>")), format: "docx", options: { maxOutputChars: 1000 },
}), (r) => ({ pass: r.truncated === true && r.textChars <= 1000 && !/[\uD800-\uDBFF]$/.test(r.text), note: r.textChars + " chars; ends on a whole code point" }), { returnText: true });

for (const c of cases) {
  const built = c.build();
  const file = join(work, "hostile-" + c.id + ".bin");
  writeFileSync(file, built.buffer);
  const t0 = performance.now();
  const res = await runChild({ file, format: built.format, options: built.options, iterations: 1, warmup: 0, returnText: c.opts.returnText === true });
  const wall = performance.now() - t0;
  if (res.failed) {
    hostile.push({ id: c.id, title: c.title, inputBytes: built.buffer.length, pass: false, note: "CRASH: code " + res.code + " signal " + res.signal + " " + res.err, ms: wall, rssMiB: 0 });
    console.error("hostile " + c.id + " CRASH");
    continue;
  }
  const verdict = c.check(res);
  hostile.push({ id: c.id, title: c.title, inputBytes: built.buffer.length, pass: verdict.pass, note: verdict.note, ms: res.times[0], rssMiB: res.peakRssDeltaKiB / 1024 });
  console.error("hostile " + c.id + " pass=" + verdict.pass + " " + fmt(res.times[0]) + "ms");
}
server.close();

// ------------------------------------------------------------------ scaling
// A linear scanner takes about 4x as long on 4x the input. A quadratic one takes about 16x.
const { extractOoxml } = await import(distEntry);
const heads = {
  docx: ["word/document.xml", '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="m">'],
  xlsx: ["xl/worksheets/sheet1.xml", '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'],
  pptx: ["ppt/slides/slide1.xml", '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="p">'],
};
const fragments = {
  docx: ['<w:p a="', "<w:p ", "<w:p>", "<w:p><w:r><w:t ", "<w:p><w:r><w:t>&", "<w:del>", "<w:p><w:del><w:r>", "<mc:AlternateContent><mc:Choice>", "<w:ruby><w:rt>", "<!--", "<w:t>&#"],
  xlsx: ['<c r="A1" ', '<c r="A1" t="s"><v>', '<row r="', '<c r="A1"><is><t>', "<si><t>", "<rPh>", '<row r="1"><c r="Z1"/></row>'],
  pptx: ["<a:p><a:r><a:t>", '<a:p a="', "<a:br", "<a:fld><a:t>"],
};
const scaling = [];
for (const format of Object.keys(fragments)) {
  const [name, head] = heads[format];
  for (const fragment of fragments[format]) {
    const ms = [];
    for (const bytes of [200000, 800000]) {
      const archive = zip([{ name, data: head + fragment.repeat(Math.ceil(bytes / fragment.length)), method: 0 }]);
      const t0 = performance.now();
      extractOoxml(archive, format);
      ms.push(performance.now() - t0);
    }
    scaling.push({ format, fragment, small: ms[0], big: ms[1], ratio: ms[1] / Math.max(ms[0], 5) });
  }
}

// --------------------------------------------------------------------- fuzz
const fuzzRuns = quick ? 5000 : 30000;
const fuzzBases = [
  ["docx", zip([{ name: "word/document.xml", method: 0, data: '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>hello</w:t></w:r><w:ins w:id="1"><w:r><w:t>ins</w:t></w:r></w:ins><w:del w:id="2"><w:r><w:delText>del</w:delText></w:r></w:del></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>' }])],
  ["xlsx", zip([{ name: "xl/sharedStrings.xml", method: 0, data: "<sst " + S + "><si><t>a</t></si><si><r><t>b</t></r><rPh><t>x</t></rPh></si></sst>" }, { name: "xl/worksheets/sheet1.xml", method: 0, data: "<worksheet " + S + '><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="inlineStr"><is><t>i</t></is></c><c r="D1"><f>1</f><v>2</v></c></row></sheetData></worksheet>' }])],
  ["pptx", zip([{ name: "ppt/slides/slide1.xml", method: 0, data: "<p:sld " + P + "><a:p><a:r><a:t>t</a:t></a:r><a:br/></a:p></p:sld>" }, { name: "ppt/notesSlides/notesSlide1.xml", method: 0, data: "<p:notes " + P + "><a:p><a:r><a:t>n</a:t></a:r></a:p></p:notes>" }])],
];
const fuzzTokens = ["<", ">", "&", '"', "]]>", "<!--", "-->", "<![CDATA[", "&#x110000;", "&#0;", "&#xD800;", "<w:p>", "</w:p>", "<w:del>", "</w:del>", "<c ", 't="s"', "<v>", "</v>", 'r="99999999999"', "<?xml", "<!DOCTYPE", "\u0000", "\ufeff"];
const fuzzRand = rng(1234);
const fuzz = { runs: fuzzRuns, threw: 0, over200ms: 0, maxMs: 0, firstThrow: null };
for (let i = 0; i < fuzzRuns; i++) {
  const [format, base] = fuzzBases[i % 3];
  let b = Buffer.from(base);
  for (let k = 1 + Math.floor(fuzzRand() * 4); k > 0; k--) {
    const op = Math.floor(fuzzRand() * 6);
    const pos = Math.floor(fuzzRand() * b.length);
    if (op === 0) for (let j = 1 + Math.floor(fuzzRand() * 8); j > 0; j--) b[Math.floor(fuzzRand() * b.length)] = Math.floor(fuzzRand() * 256);
    else if (op === 1) b = Buffer.concat([b.subarray(0, pos), b.subarray(pos + Math.floor(fuzzRand() * 40))]);
    else if (op === 2) b = Buffer.concat([b.subarray(0, pos), b.subarray(pos, pos + Math.floor(fuzzRand() * 60)), b.subarray(pos)]);
    else if (op === 3) b = Buffer.concat([b.subarray(0, pos), Buffer.from(fuzzTokens[Math.floor(fuzzRand() * fuzzTokens.length)]), b.subarray(pos)]);
    else if (op === 4) b = b.subarray(0, Math.max(1, pos));
    else b[pos] ^= 1 << Math.floor(fuzzRand() * 8);
  }
  const t0 = performance.now();
  try {
    if (typeof extractOoxml(b, format).text !== "string") throw new Error("text is not a string");
  } catch (error) {
    fuzz.threw++;
    fuzz.firstThrow ??= format + ": " + String(error).slice(0, 120);
  }
  const dt = performance.now() - t0;
  fuzz.maxMs = Math.max(fuzz.maxMs, dt);
  if (dt > 200) fuzz.over200ms++;
}

// ------------------------------------------------------------------ report
const cpu = cpus()[0]?.model ?? "unknown";
const meta = {
  package: pkg.name, version: pkg.version, node: process.version, os: platform() + " " + release(), cpu, cores: cpus().length,
  memGiB: Math.round(totalmem() / 1024 ** 3), quick, fixtureCrc32: fixtureHashes,
};
mkdirSync(outDir, { recursive: true });
writeFileSync(join(outDir, "results.json"), JSON.stringify({ meta, throughput, hostile, scaling, fuzz }, null, 2) + "\n");

const kib = (b) => (b >= MiB ? fmt(b / MiB, 2) + " MiB" : fmt(b / 1024, 1) + " KiB");
let md = "# " + pkg.name + " " + pkg.version + ": benchmark and hostile-input report\n\nThe numbers are for the source tree this report is committed with. It includes the unreleased fix recorded in CHANGELOG.md; section 6 compares it with the published " + (baselinePath ? JSON.parse(readFileSync(baselinePath, "utf8")).meta.version : pkg.version) + ".\n\n";
md += "Generated by `scripts/benchmark.mjs` on " + meta.os + ", " + meta.cpu + " (" + meta.cores + " cores, " + meta.memGiB + " GiB RAM), Node " + meta.node + (quick ? " (quick mode)" : "") + ".\n\n";
md += "Every document here is generated in code from a fixed seed. No real documents are read or committed. Absolute speed depends on your machine; the correctness and safety results do not.\n\n";
md += "Reproduce: `npm ci && npm run build && npm run benchmark`\n\n";
md += "## 1. Throughput\n\nEach row is one fixture extracted repeatedly in a fresh Node process (after warm-up), single thread, default options (the pptx fixtures raise maxEntries to 100,000 so decks past 512 slides are read whole; see the hostile section for the default). p50 and p95 are per-document latency. Peak RSS is the growth of the process high-water mark during one extraction in its own fresh process.\n\n";
md += "| Format | Size tier | Archive | XML inflated | Runs | p50 ms | p95 ms | Docs/sec | Archive MiB/s | XML MiB/s | Peak RSS, one extraction |\n| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |\n";
for (const t of throughput) md += "| " + t.format + " | " + t.tier + " | " + kib(t.archiveBytes) + " | " + kib(t.xmlBytes) + " | " + t.iterations + " | " + fmt(t.p50, 2) + " | " + fmt(t.p95, 2) + " | " + fmt(t.docsPerSec, 1) + " | " + fmt(t.archiveMiBps, 1) + " | " + fmt(t.xmlMiBps, 1) + " | " + fmt(t.peakRssDeltaMiB, 0) + " MiB |\n";
md += "\n## 2. Correctness on the synthetic corpus\n\nEvery fixture is built with the text it should produce. The check compares the extracted lines with the expected lines, in order, character for character.\n\n";
md += "| Format | Size tier | Expected lines | Output lines | Exact, in order | Tracked deletions leaked | Documented-unread text found |\n| --- | --- | --- | --- | --- | --- | --- |\n";
for (const t of throughput) md += "| " + t.format + " | " + t.tier + " | " + t.expectedLines + " | " + t.outputLines + " | " + (t.exactInOrder ? "yes" : "NO") + " | " + t.deletedLeaked + " of " + t.deletedChecked + " | " + t.unsupportedFound + " of " + t.unsupportedChecked + " |\n";
md += "\nThe docx fixtures contain tables, tracked insertions and deletions, footnotes, comments, a header and a footer, and paragraphs split across runs. The xlsx fixtures use shared strings, inline strings, integers, decimals, numeric formula results and string formula results. The pptx fixtures have six paragraphs and a speaker note per slide.\n\n";
md += "Headers, footers, footnotes and comments are documented as not read. The last column counts their marker text in the output, so a value of 0 confirms the documented behaviour rather than hiding a gap.\n\n";
md += "## 3. Hostile input\n\nEach case runs in its own process with default options unless stated. Pass means the case did what the README promises: no crash, no hang, no file written, no network request, bounded output.\n\n";
md += "| Case | Input | Time ms | Peak RSS over baseline | Result |\n| --- | --- | --- | --- | --- |\n";
for (const h of hostile) md += "| " + h.title + " | " + kib(h.inputBytes) + " | " + fmt(h.ms, 1) + " | " + fmt(h.rssMiB, 0) + " MiB | " + (h.pass ? "pass" : "**FAIL**") + ": " + h.note + " |\n";
md += "\n" + hostile.filter((h) => h.pass).length + " of " + hostile.length + " hostile cases pass.\n\n";
const tick = "\x60";
md += "## 4. Scaling probe\n\nEach fragment is repeated to fill 200 KB, then 800 KB, of one XML part. A linear scanner takes about 4x as long on 4x the input; a quadratic one takes about 16x. Anything over 10x is flagged (times under 5 ms are rounded up to 5 ms so timer noise cannot trigger it).\n\n";
md += "| Format | Repeated fragment | 200 KB ms | 800 KB ms | Ratio |\n| --- | --- | --- | --- | --- |\n";
for (const t of scaling) md += "| " + t.format + " | " + tick + t.fragment + tick + " | " + fmt(t.small, 1) + " | " + fmt(t.big, 1) + " | " + fmt(t.ratio, 1) + "x" + (t.ratio > 10 ? " **SUPERLINEAR**" : "") + " |\n";
md += "\n" + scaling.filter((t) => t.ratio > 10).length + " of " + scaling.length + " fragments scale worse than 10x.\n\n";
md += "## 5. Mutation fuzzing\n\n" + fuzz.runs + " archives, each a small valid docx, xlsx or pptx with 1 to 4 seeded mutations: flipped bytes, deleted or duplicated ranges, truncation, and inserted XML metacharacters such as " + tick + "<![CDATA[" + tick + ", " + tick + "&#xD800;" + tick + " and " + tick + "<!DOCTYPE" + tick + ".\n\n";
md += "- Exceptions thrown: **" + fuzz.threw + "**" + (fuzz.firstThrow ? " (first: " + fuzz.firstThrow + ")" : "") + "\n- Slowest single extraction: " + fmt(fuzz.maxMs, 1) + " ms\n- Extractions over 200 ms: " + fuzz.over200ms + "\n\n";
if (baselinePath) {
  const base = JSON.parse(readFileSync(baselinePath, "utf8"));
  const v = base.meta.version;
  md += "## 6. Before and after\n\nThe same suite run against " + base.meta.package + " " + v + " (the npm release before this change) and against the current source, on the same machine. Only cases that differ or take over a second are listed.\n\n";
  md += "| Hostile case | " + v + " ms | Current ms | " + v + " result |\n| --- | --- | --- | --- |\n";
  for (const h of hostile) {
    const b = base.hostile.find((x) => x.id === h.id);
    if (b && (b.ms > 1000 || h.ms > 1000 || b.pass !== h.pass)) md += "| " + h.title + " | " + fmt(b.ms, 0) + " | " + fmt(h.ms, 0) + " | " + (b.pass ? "pass" : "**FAIL**") + " |\n";
  }
  const bs = base.scaling.filter((t) => t.ratio > 10);
  md += "\nScaling probe, fragments over 10x on " + v + ": " + (bs.length ? bs.map((t) => tick + t.fragment + tick + " (" + fmt(t.ratio, 0) + "x, " + fmt(t.big, 0) + " ms for 800 KB)").join(", ") : "none") + ". Current source: " + scaling.filter((t) => t.ratio > 10).length + ".\n\n";
}
md += "## Limits of this benchmark\n\n- Synthetic documents only. Real Word, Excel and PowerPoint files are messier; this does not replace testing on your own corpus.\n- One machine, one Node version. Compare relative sizes and behaviour, not the absolute figures.\n- Extraction is synchronous. The zip-bomb cases show the cost is bounded by `maxXmlBytes`, not that it is free: run untrusted input in a worker with a timeout.\n- Peak RSS is the growth of the process high-water mark (VmHWM on Linux) between loading the input file and finishing, so it includes the V8 heap growth and the decoded text but not the input file itself.\n";
writeFileSync(join(outDir, "report.md"), md);
rmSync(work, { recursive: true, force: true });
console.log("wrote " + join(outDir, "report.md"));
const failures = hostile.filter((h) => !h.pass).length + throughput.filter((t) => !t.exactInOrder || t.deletedLeaked > 0).length;
if (failures > 0) { console.error(failures + " check(s) failed"); process.exit(2); }
