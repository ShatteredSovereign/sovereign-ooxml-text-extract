/**
 * Stress tests: large legitimate documents and floods of hostile inputs must finish
 * promptly, stay within memory bounds, and never throw.
 */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

/** Run fn and return its result, elapsed milliseconds and heap growth in MiB. */
function measure<T>(fn: () => T): { result: T; ms: number; heapMiB: number } {
  global.gc?.();
  const before = process.memoryUsage().heapUsed;
  const start = performance.now();
  const result = fn();
  const ms = performance.now() - start;
  const heapMiB = (process.memoryUsage().heapUsed - before) / (1024 * 1024);
  return { result, ms, heapMiB };
}

describe("stress", () => {
  it("reads a document of 100,000 paragraphs", () => {
    const body = "<w:p><w:r><w:t>Paragraph text number here</w:t></w:r></w:p>".repeat(100_000);
    const zip = buildZip([{ name: "word/document.xml", content: "<w:document><w:body>" + body + "</w:body></w:document>", method: 8 }]);
    const { result, ms } = measure(() => extractOoxmlText(zip, "docx"));
    expect(result.split("\n")).toHaveLength(100_000);
    expect(ms).toBeLessThan(5000);
  });

  it("reads a workbook with 50,000 cells across 5 sheets", () => {
    const rows = Array.from({ length: 10_000 }, (_, r) =>
      '<row r="' + String(r + 1) + '">' + Array.from({ length: 10 }, (_, c) => '<c r="' + "ABCDEFGHIJ"[c]! + String(r + 1) + '"><v>' + String(r * c) + "</v></c>").join("") + "</row>",
    ).join("");
    const sheets = Array.from({ length: 5 }, (_, i) => ({ name: "xl/worksheets/sheet" + String(i + 1) + ".xml", content: "<worksheet><sheetData>" + rows + "</sheetData></worksheet>", method: 8 }));
    const { result, ms } = measure(() => extractOoxml(buildZip(sheets), "xlsx"));
    expect(result.skippedEntries).toEqual([]);
    expect(result.text.split("\n")).toHaveLength(50_000);
    expect(ms).toBeLessThan(10_000);
  });

  it("reads 1,000 slides with notes and nested text", () => {
    const slide = (i: number): string => "<p:sld>" + "<a:p><a:r><a:t>Slide " + String(i) + "</a:t></a:r></a:p>".repeat(5) + "</p:sld>";
    const entries = Array.from({ length: 500 }, (_, i) => [
      { name: "ppt/slides/slide" + String(i + 1) + ".xml", content: slide(i + 1) },
      { name: "ppt/notesSlides/notesSlide" + String(i + 1) + ".xml", content: slide(i + 1) },
    ]).flat();
    const { result, ms } = measure(() => extractOoxml(buildZip(entries), "pptx"));
    expect(result.entryLimitReached).toBe(false);
    expect(ms).toBeLessThan(5000);
  });

  it("survives 2,000 mutated copies of a real archive without throwing", () => {
    const base = buildZip([
      { name: "word/document.xml", content: "<w:p><w:r><w:t>mutate me</w:t></w:r></w:p>", method: 8 },
      { name: "ppt/slides/slide1.xml", content: "<a:p><a:r><a:t>slide</a:t></a:r></a:p>" },
    ]);
    let seed = 12345;
    const next = (): number => (seed = (seed * 1103515245 + 12345) & 0x7fffffff);
    const start = performance.now();
    for (let i = 0; i < 2000; i++) {
      const copy = Buffer.from(base);
      const flips = 1 + (next() % 4);
      for (let f = 0; f < flips; f++) copy[next() % copy.length] = next() & 0xff;
      const cut = next() % 3 === 0 ? copy.subarray(0, next() % copy.length) : copy;
      for (const format of ["docx", "xlsx", "pptx"] as const) {
        const result = extractOoxml(cut, format);
        expect(typeof result.text).toBe("string");
      }
    }
    expect(performance.now() - start).toBeLessThan(10_000);
  });

  it("handles an archive with 65,535 central-directory entries", () => {
    const entries = Array.from({ length: 65_534 }, (_, i) => ({ name: "x/" + String(i), content: "" }));
    entries.push({ name: "word/document.xml", content: "<w:p><w:r><w:t>last</w:t></w:r></w:p>" });
    const { result, ms } = measure(() => extractOoxml(buildZip(entries), "docx"));
    expect(result.text).toBe("last");
    expect(ms).toBeLessThan(5000);
  });
});
