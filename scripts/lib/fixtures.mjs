/**
 * Synthetic Office fixtures, built in code from a fixed seed. Shared by scripts/benchmark.mjs and
 * scripts/demo.mjs. No real documents are read or written: every string comes from the generators here.
 */
import { crc32, deflateRawSync } from "node:zlib";

// Seeded generator (mulberry32) so every run builds byte-identical fixtures.
export function rng(seed) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

// --------------------------------------------------------------- ZIP writer
/** Build a ZIP from entries: {name, data, method?, declaredSize?, flags?}. */
export function zip(entries, opts = {}) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const e of entries) {
    const name = Buffer.isBuffer(e.name) ? e.name : Buffer.from(e.name);
    const plain = Buffer.isBuffer(e.data) ? e.data : Buffer.from(e.data);
    const method = e.method ?? 8;
    const body = method === 8 ? deflateRawSync(plain, { level: 6 }) : plain;
    const size = e.declaredSize ?? plain.length;
    const crc = crc32(plain);
    const flags = e.flags ?? 0;
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(body.length, 18);
    local.writeUInt32LE(size, 22);
    local.writeUInt16LE(name.length, 26);
    locals.push(local, name, body);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(flags, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(body.length, 20);
    central.writeUInt32LE(size, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt32LE(offset, 42);
    centrals.push(central, name);
    offset += 30 + name.length + body.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cd.length, 12);
  eocd.writeUInt32LE(opts.centralOffset ?? offset, 16);
  return Buffer.concat([...locals, cd, eocd]);
}

// ------------------------------------------------------------ text material
export const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const SPECIAL = ["Café", "naïve", "日本語", "Ünïcödé", "R&D", "a<b", "x>y", "Q4 \u{1F680}", "50%", "O'Neil"];
export function vocabulary(rand) {
  const syll = ["ra", "ve", "lon", "mi", "tar", "qui", "zen", "bo", "fa", "lu", "sa", "kor", "den", "pli", "ox"];
  const words = [];
  for (let i = 0; i < 1500; i++) {
    let w = "";
    for (let n = 2 + Math.floor(rand() * 3); n > 0; n--) w += syll[Math.floor(rand() * syll.length)];
    words.push(w);
  }
  return words.concat(SPECIAL);
}
export function sentence(rand, vocab, minWords, maxWords) {
  const n = minWords + Math.floor(rand() * (maxWords - minWords + 1));
  const out = [];
  for (let i = 0; i < n; i++) out.push(vocab[Math.floor(rand() * vocab.length)]);
  return out.join(" ");
}
/** Split text into runs at spaces, so the extractor has to rejoin them. */
export function safeRuns(rand, text) {
  // Avoid surrogate-splitting complexity: split only on ASCII-safe boundaries (spaces).
  const words = text.split(" ");
  const runs = [];
  let cur = [];
  for (const w of words) {
    cur.push(w);
    if (rand() < 0.3) {
      runs.push(cur.join(" ") + " ");
      cur = [];
    }
  }
  if (cur.length) runs.push(cur.join(" "));
  else if (runs.length) runs[runs.length - 1] = runs[runs.length - 1].trimEnd();
  return runs;
}
const wRun = (t) => '<w:r><w:t xml:space="preserve">' + esc(t) + "</w:t></w:r>";

// -------------------------------------------------------------- DOCX builder
export const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
export function buildDocx(targetXmlBytes, seed) {
  const rand = rng(seed);
  const vocab = vocabulary(rand);
  const expected = [];
  const body = [];
  const absent = []; // text that must NOT appear (tracked deletions)
  const unsupported = []; // text in parts the package documents as not read
  let bytes = 0;
  let n = 0;
  while (bytes < targetXmlBytes) {
    const kind = n % 25;
    let chunk;
    if (kind === 7) {
      // table 3x3
      const rows = [];
      for (let r = 0; r < 3; r++) {
        const cells = [];
        for (let c = 0; c < 3; c++) {
          const t = "TBL" + n + "r" + r + "c" + c + " " + sentence(rand, vocab, 2, 6);
          expected.push(t);
          cells.push("<w:tc><w:p>" + wRun(t) + "</w:p></w:tc>");
        }
        rows.push("<w:tr>" + cells.join("") + "</w:tr>");
      }
      chunk = "<w:tbl>" + rows.join("") + "</w:tbl>";
    } else if (kind === 11) {
      // tracked change: kept insertion, dropped deletion
      const keep = "INS" + n + " " + sentence(rand, vocab, 3, 8);
      const gone = "DEL" + n + " " + sentence(rand, vocab, 3, 8);
      absent.push("DEL" + n + " ");
      expected.push("Before " + keep + " after");
      chunk =
        "<w:p>" + wRun("Before ") +
        '<w:ins w:id="' + n + '" w:author="A" w:date="2026-01-01T00:00:00Z">' + wRun(keep) + "</w:ins>" +
        '<w:del w:id="' + (n + 1000000) + '" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve">' + esc(gone) + "</w:delText></w:r></w:del>" +
        wRun(" after") + "</w:p>";
    } else if (kind === 13) {
      const t = "FN" + n + " " + sentence(rand, vocab, 3, 8);
      unsupported.push("FNTEXT" + n);
      const base = "Noted" + n + " " + sentence(rand, vocab, 4, 9);
      expected.push(base);
      chunk = "<w:p>" + wRun(base) + '<w:r><w:footnoteReference w:id="' + n + '"/></w:r></w:p>';
      void t;
    } else if (kind === 17) {
      const base = "Reviewed" + n + " " + sentence(rand, vocab, 4, 9);
      expected.push(base);
      unsupported.push("CMTTEXT" + n);
      chunk =
        '<w:p><w:commentRangeStart w:id="' + n + '"/>' + wRun(base) + '<w:commentRangeEnd w:id="' + n + '"/>' +
        '<w:r><w:commentReference w:id="' + n + '"/></w:r></w:p>';
    } else {
      const t = "P" + n + " " + sentence(rand, vocab, 8, 28);
      expected.push(t);
      const runs = safeRuns(rand, t).map(wRun).join("");
      chunk = "<w:p><w:pPr><w:pStyle w:val=\"Normal\"/></w:pPr>" + runs + "</w:p>";
    }
    body.push(chunk);
    bytes += chunk.length;
    n++;
  }
  const doc =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ' + W + "><w:body>" + body.join("") +
    '<w:sectPr><w:headerReference w:type="default" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></w:sectPr></w:body></w:document>';
  unsupported.push("HEADERTEXT", "FOOTERTEXT");
  const header = '<?xml version="1.0"?><w:hdr ' + W + "><w:p>" + wRun("HEADERTEXT running header") + "</w:p></w:hdr>";
  const footer = '<?xml version="1.0"?><w:ftr ' + W + "><w:p>" + wRun("FOOTERTEXT page footer") + "</w:p></w:ftr>";
  const fn = [], cm = [];
  for (let i = 0; i < n; i++) {
    if (i % 25 === 13) fn.push('<w:footnote w:id="' + i + '"><w:p>' + wRun("FNTEXT" + i + " footnote body") + "</w:p></w:footnote>");
    if (i % 25 === 17) cm.push('<w:comment w:id="' + i + '" w:author="A"><w:p>' + wRun("CMTTEXT" + i + " comment body") + "</w:p></w:comment>");
  }
  const footnotes = '<?xml version="1.0"?><w:footnotes ' + W + ">" + fn.join("") + "</w:footnotes>";
  const comments = '<?xml version="1.0"?><w:comments ' + W + ">" + cm.join("") + "</w:comments>";
  const parts = [
    { name: "[Content_Types].xml", data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>' },
    { name: "word/document.xml", data: doc },
    { name: "word/header1.xml", data: header },
    { name: "word/footer1.xml", data: footer },
    { name: "word/footnotes.xml", data: footnotes },
    { name: "word/comments.xml", data: comments },
  ];
  const xmlBytes = parts.reduce((s, p) => s + Buffer.byteLength(p.data), 0);
  return { buffer: zip(parts), expected, absent, unsupported, xmlBytes, units: n };
}

// -------------------------------------------------------------- XLSX builder
export const S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
export function buildXlsx(targetXmlBytes, seed) {
  const rand = rng(seed);
  const vocab = vocabulary(rand);
  const shared = [];
  const sharedIndex = new Map();
  const sheets = [];
  const expectedLines = [];
  const colName = (i) => String.fromCharCode(65 + i);
  let bytes = 0;
  let sheetNo = 1;
  let rowNo = 1;
  let rows = [];
  let sheetExpected = [];
  const flush = () => {
    if (!rows.length) return;
    sheets.push({ name: "xl/worksheets/sheet" + sheetNo + ".xml", data: '<?xml version="1.0"?><worksheet ' + S + "><sheetData>" + rows.join("") + "</sheetData></worksheet>" });
    expectedLines.push(...sheetExpected);
    sheetNo++;
    rows = [];
    sheetExpected = [];
    rowNo = 1;
  };
  while (bytes < targetXmlBytes) {
    const cells = [];
    const exp = [];
    // col A: shared string, B: inline string, C: integer, D: decimal, E: formula with numeric cache, F: formula with string cache
    const s1 = "S" + rowNo + " " + sentence(rand, vocab, 1, 4);
    let idx = sharedIndex.get(s1);
    if (idx === undefined) {
      idx = shared.length;
      shared.push(s1);
      sharedIndex.set(s1, idx);
    }
    cells.push('<c r="A' + rowNo + '" t="s"><v>' + idx + "</v></c>");
    exp.push(s1);
    const s2 = "I" + rowNo + " " + sentence(rand, vocab, 1, 3);
    cells.push('<c r="B' + rowNo + '" t="inlineStr"><is><t>' + esc(s2) + "</t></is></c>");
    exp.push(s2);
    const iv = String(Math.floor(rand() * 1e6));
    cells.push('<c r="C' + rowNo + '"><v>' + iv + "</v></c>");
    exp.push(iv);
    const dv = (rand() * 1000).toFixed(4);
    cells.push('<c r="D' + rowNo + '"><v>' + dv + "</v></c>");
    exp.push(dv);
    const fv = String(Number(iv) + Number(dv));
    cells.push('<c r="E' + rowNo + '"><f>C' + rowNo + "+D" + rowNo + "</f><v>" + fv + "</v></c>");
    exp.push(fv);
    const fs = "F" + rowNo;
    cells.push('<c r="F' + rowNo + '" t="str"><f>"F"&amp;ROW()</f><v>' + fs + "</v></c>");
    exp.push(fs);
    void colName;
    const row = '<row r="' + rowNo + '">' + cells.join("") + "</row>";
    rows.push(row);
    sheetExpected.push(exp.join("\t"));
    bytes += row.length;
    rowNo++;
    if (rows.length >= 20000) flush();
  }
  flush();
  const sst = '<?xml version="1.0"?><sst ' + S + ">" + shared.map((s) => "<si><t>" + esc(s) + "</t></si>").join("") + "</sst>";
  const parts = [
    { name: "[Content_Types].xml", data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>' },
    { name: "xl/workbook.xml", data: '<?xml version="1.0"?><workbook ' + S + '><sheets><sheet name="S" sheetId="1"/></sheets></workbook>' },
    { name: "xl/sharedStrings.xml", data: sst },
    ...sheets,
  ];
  const xmlBytes = parts.reduce((s, p) => s + Buffer.byteLength(p.data), 0);
  return { buffer: zip(parts), expected: expectedLines, absent: [], unsupported: [], xmlBytes, units: expectedLines.length, sheets: sheets.length };
}

// -------------------------------------------------------------- PPTX builder
export const P = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const aPara = (t) => "<a:p><a:r><a:t>" + esc(t) + "</a:t></a:r></a:p>";
export function buildPptx(targetXmlBytes, seed) {
  const rand = rng(seed);
  const vocab = vocabulary(rand);
  const parts = [{ name: "[Content_Types].xml", data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>' }];
  const expected = [];
  let bytes = 0;
  let n = 1;
  while (bytes < targetXmlBytes) {
    const lines = ["SLIDE" + n + " title " + sentence(rand, vocab, 2, 6)];
    for (let i = 0; i < 6; i++) lines.push("S" + n + "B" + i + " " + sentence(rand, vocab, 5, 16));
    const notes = "NOTES" + n + " " + sentence(rand, vocab, 8, 30);
    const slide = '<?xml version="1.0"?><p:sld ' + P + "><p:cSld><p:spTree><p:sp><p:txBody>" + lines.map(aPara).join("") + "</p:txBody></p:sp></p:spTree></p:cSld></p:sld>";
    const note = '<?xml version="1.0"?><p:notes ' + P + "><p:cSld><p:spTree><p:sp><p:txBody>" + aPara(notes) + "</p:txBody></p:sp></p:spTree></p:cSld></p:notes>";
    parts.push({ name: "ppt/slides/slide" + n + ".xml", data: slide }, { name: "ppt/notesSlides/notesSlide" + n + ".xml", data: note });
    expected.push(...lines, notes);
    bytes += slide.length + note.length;
    n++;
  }
  const xmlBytes = parts.reduce((s, p) => s + Buffer.byteLength(p.data), 0);
  return { buffer: zip(parts), expected, absent: [], unsupported: [], xmlBytes, units: n - 1 };
}

