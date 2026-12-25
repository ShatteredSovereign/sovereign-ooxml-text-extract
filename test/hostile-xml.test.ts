/**
 * Tests for malformed and hostile XML inside an otherwise valid archive: start
 * tags with no end tag, tag-name prefixes, and inputs that make naive regular
 * expressions run in quadratic time.
 */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { blocks, elements } from "../src/xml.js";
import { buildZip } from "./helpers/zip.js";

/** Milliseconds `fn` takes to run once. */
function timed(fn: () => unknown): number {
  const start = performance.now();
  fn();
  return performance.now() - start;
}

describe("elements", () => {
  it("returns attributes and inner text, and marks self-closing tags", () => {
    expect(elements('<c r="A1" t="s"><v>0</v></c><c r="B1"/>', "c")).toEqual([
      { outer: '<c r="A1" t="s"><v>0</v></c>', attrs: ' r="A1" t="s"', inner: "<v>0</v>" },
      { outer: '<c r="B1"/>', attrs: ' r="B1"/', inner: undefined },
    ]);
  });

  it("does not match a longer tag name that shares the prefix", () => {
    expect(blocks("<w:pPr>x</w:pPr><w:p>y</w:p>", "w:p")).toEqual(["<w:p>y</w:p>"]);
  });

  it("accepts any whitespace after the tag name", () => {
    expect(blocks('<si\n  a="1">x</si><si\t/>', "si")).toEqual(['<si\n  a="1">x</si>', "<si\t/>"]);
  });

  it("still finds self-closing elements after a start tag that is never closed", () => {
    expect(blocks("<si><t>a</t></si><si><t>b</t><si/><si/>", "si")).toEqual(["<si><t>a</t></si>", "<si/>", "<si/>"]);
  });

  it("stops at a start tag that is cut off before its >", () => {
    expect(blocks("<w:p>a</w:p><w:p attr=", "w:p")).toEqual(["<w:p>a</w:p>"]);
  });
});

describe("hostile XML", () => {
  // Each body is a few megabytes of XML that compresses to a few kilobytes.
  // With the earlier lazy-regex scanner the first case took about a minute at
  // 80,000 paragraphs; linear scanning finishes in milliseconds.
  const N = 200_000;

  it("handles many paragraphs with no end tag in linear time (docx)", () => {
    const zip = buildZip([{ name: "word/document.xml", content: "<w:p><w:r><w:t>x</w:t></w:r>".repeat(N), method: 8 }]);
    let text = "unset";
    expect(timed(() => (text = extractOoxmlText(zip, "docx")))).toBeLessThan(2000);
    expect(text).toBe("");
  });

  it("handles many paragraph start tags that never reach a > in linear time (docx)", () => {
    // Each start tag looked for a > that did not exist, scanning to the end of the part every time:
    // about 12 seconds for this input before the fix, and over a minute at 800,000 tags.
    const body = '<w:document><w:body><w:p><w:r><w:t>kept</w:t></w:r></w:p>' + '<w:p a="'.repeat(2 * N);
    const zip = buildZip([{ name: "word/document.xml", content: body, method: 8 }]);
    let text = "unset";
    expect(timed(() => (text = extractOoxmlText(zip, "docx")))).toBeLessThan(2000);
    expect(text).toBe("kept");
  });

  it("handles many unclosed rows, cells and shared strings in linear time (xlsx)", () => {
    const zip = buildZip([
      { name: "xl/sharedStrings.xml", content: "<sst>" + "<si><t>x</t>".repeat(N), method: 8 },
      { name: "xl/worksheets/sheet1.xml", content: "<row>" + '<c t="s"><v>0</v>'.repeat(N), method: 8 },
    ]);
    expect(timed(() => extractOoxml(zip, "xlsx"))).toBeLessThan(2000);
  });

  it("handles text tags whose start tag never ends in linear time (pptx)", () => {
    const zip = buildZip([{ name: "ppt/slides/slide1.xml", content: `<a:p>${"<a:t x ".repeat(N)}</a:p>`, method: 8 }]);
    expect(timed(() => extractOoxml(zip, "pptx"))).toBeLessThan(2000);
  });

  it("treats a self-closing row as an empty row", () => {
    const sheet = '<row r="1"/><row r="2"><c t="inlineStr"><is><t>b</t></is></c></row>';
    expect(extractOoxmlText(buildZip([{ name: "xl/worksheets/sheet1.xml", content: sheet }]), "xlsx")).toBe("b");
  });
});

describe("review red-team: hostile XML", () => {
  const N = 200_000;

  it("keeps review scan linear on unterminated start tags and huge attribute values", () => {
    const body =
      "<w:document><w:body><w:p><w:r><w:t>kept</w:t></w:r></w:p>" +
      '<w:del attr="' + "x".repeat(500_000) + '">' +
      '<w:p a="'.repeat(N);
    const zip = buildZip([{ name: "word/document.xml", content: body, method: 8 }]);
    let score = -1;
    expect(timed(() => (score = extractOoxml(zip, "docx", { review: true }).review!.fidelityScore))).toBeLessThan(2000);
    expect(score).toBeLessThan(100);
  });

  it("keeps xlsx review scan linear on 200,000 unclosed cells", () => {
    const zip = buildZip([
      { name: "xl/worksheets/sheet1.xml", content: "<row>" + '<c t="e"><f>1</f><v>#REF!</v>'.repeat(N), method: 8 },
    ]);
    expect(timed(() => extractOoxml(zip, "xlsx", { review: true }))).toBeLessThan(2000);
  });
  it("leaves Object.prototype entity names untouched instead of crashing decodeEntities", () => {
    const body = "<w:document><w:body><w:p><w:r><w:t>&constructor; &toString; &valueOf; &hasOwnProperty; &amp;</w:t></w:r></w:p></w:body></w:document>";
    const zip = buildZip([{ name: "word/document.xml", content: body, method: 8 }]);
    const text = extractOoxmlText(zip, "docx");
    expect(text).toBe("&constructor; &toString; &valueOf; &hasOwnProperty; &");
  });

  it("ignores truncated central-directory entry names cleanly without corrupt output", () => {
    // Minimal ZIP with EOCD pointing to a central-directory header whose nameLength extends past EOF.
    const cd = Buffer.alloc(46 + 4);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(40, 28); // claims 40-byte name when only 4 bytes remain
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(1, 10);
    eocd.writeUInt32LE(cd.length, 12);
    eocd.writeUInt32LE(0, 16);
    const malformed = Buffer.concat([cd, eocd]);
    const res = extractOoxml(malformed, "docx");
    expect(res.text).toBe("");
  });
});
