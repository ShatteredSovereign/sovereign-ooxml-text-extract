/** Tests for size limits, entry limits and entries that cannot be read. */
import { deflateRawSync } from "node:zlib";
import { describe, expect, it } from "vitest";
import { extractOoxml } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

const MIB = 1024 * 1024;

/** Slide XML containing a single marker string. */
function slide(marker: string): string {
  return `<p:sld><a:p><a:r><a:t>${marker}</a:t></a:r></a:p></p:sld>`;
}

describe("entry limit", () => {
  const entries = Array.from({ length: 1025 }, (_, i) => ({
    name: `ppt/slides/slide${String(i + 1)}.xml`,
    content: slide(`MARK${String(i + 1)}`),
  }));

  it("reads at most 1,024 parts by default and says so", () => {
    const result = extractOoxml(buildZip(entries), "pptx");
    expect(result.text).toContain("MARK1024");
    expect(result.text).not.toContain("MARK1025");
    expect(result.entryLimitReached).toBe(true);
  });

  it("reads a 500-slide deck with speaker notes in full by default", () => {
    const deck = Array.from({ length: 500 }, (_, i) => [
      { name: `ppt/slides/slide${String(i + 1)}.xml`, content: slide(`S${String(i + 1)}`) },
      { name: `ppt/notesSlides/notesSlide${String(i + 1)}.xml`, content: slide(`N${String(i + 1)}`) },
    ]).flat();
    const result = extractOoxml(buildZip(deck), "pptx");
    expect(result.entryLimitReached).toBe(false);
    expect(result.text.split("\n")).toHaveLength(1000);
    expect(result.text.endsWith("S500\nN500")).toBe(true);
  });

  it("honours a custom limit", () => {
    const result = extractOoxml(buildZip(entries), "pptx", { maxEntries: 2 });
    expect(result.text).toBe("MARK1\nMARK2");
    expect(result.entryLimitReached).toBe(true);
  });

  it("does not report the limit when every part fits exactly", () => {
    const result = extractOoxml(buildZip(entries.slice(0, 2)), "pptx", { maxEntries: 2 });
    expect(result.entryLimitReached).toBe(false);
  });
});

describe("output limit", () => {
  it("truncates text to maxOutputChars and says so", () => {
    const zip = buildZip([{ name: "ppt/slides/slide1.xml", content: slide("0123456789") }]);
    expect(extractOoxml(zip, "pptx", { maxOutputChars: 4 })).toMatchObject({ text: "0123", truncated: true });
  });

  it("does not truncate text that fits", () => {
    const zip = buildZip([{ name: "ppt/slides/slide1.xml", content: slide("0123456789") }]);
    expect(extractOoxml(zip, "pptx", { maxOutputChars: 10 })).toMatchObject({ text: "0123456789", truncated: false });
  });
});

describe("size limit", () => {
  it("skips an entry that declares more than the limit", () => {
    const zip = buildZip([{ name: "word/document.xml", content: "<w:p/>", method: 8, declaredSize: 20 * MIB }]);
    expect(extractOoxml(zip, "docx")).toMatchObject({
      text: "",
      skippedEntries: [{ name: "word/document.xml", reason: "size-limit" }],
    });
  });

  it("skips a stored entry whose real data exceeds the limit despite a small declared size", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: "x", declaredSize: 32, rawData: Buffer.alloc(16 * MIB + 8, 0x41) },
    ]);
    expect(extractOoxml(zip, "docx").skippedEntries).toEqual([{ name: "word/document.xml", reason: "size-limit" }]);
  });

  it("stops a deflate bomb that declares a tiny size", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: "x", method: 8, declaredSize: 10, rawData: deflateRawSync(Buffer.alloc(17 * MIB, 0x41)) },
    ]);
    expect(extractOoxml(zip, "docx").skippedEntries).toEqual([{ name: "word/document.xml", reason: "size-limit" }]);
  });

  it("applies the limit across all parts, using what earlier parts already consumed", () => {
    const zip = buildZip([
      { name: "ppt/slides/slide1.xml", content: slide("first") },
      { name: "ppt/slides/slide2.xml", content: slide("second") },
    ]);
    const firstSize = Buffer.byteLength(slide("first"));
    const result = extractOoxml(zip, "pptx", { maxXmlBytes: firstSize + 1 });
    expect(result.text).toBe("first");
    expect(result.skippedEntries).toEqual([{ name: "ppt/slides/slide2.xml", reason: "size-limit" }]);
  });
});

describe("unreadable entries", () => {
  it("skips encrypted entries", () => {
    const zip = buildZip([{ name: "word/document.xml", content: "<w:p/>", flags: 1 }]);
    expect(extractOoxml(zip, "docx").skippedEntries).toEqual([{ name: "word/document.xml", reason: "encrypted" }]);
  });

  it("skips entries that use an unsupported compression method", () => {
    const zip = buildZip([{ name: "word/document.xml", content: "<w:p/>", method: 12 }]);
    expect(extractOoxml(zip, "docx").skippedEntries).toEqual([
      { name: "word/document.xml", reason: "unsupported-compression" },
    ]);
  });

  it("skips corrupt deflate data and keeps reading other parts", () => {
    const zip = buildZip([
      { name: "ppt/slides/slide1.xml", content: "x", method: 8, rawData: Buffer.from([0xff, 0xff, 0xff, 0xff]) },
      { name: "ppt/slides/slide2.xml", content: slide("still here") },
    ]);
    const result = extractOoxml(zip, "pptx");
    expect(result.text).toBe("still here");
    expect(result.skippedEntries).toEqual([{ name: "ppt/slides/slide1.xml", reason: "inflate-error" }]);
  });

  it("skips an entry whose data runs past the end of the archive", () => {
    const zip = buildZip([{ name: "word/document.xml", content: "<w:p/>" }]);
    zip.writeUInt32LE(5000, zip.length - 22 - 46 - "word/document.xml".length + 20); // central compressed size
    expect(extractOoxml(zip, "docx").skippedEntries).toEqual([{ name: "word/document.xml", reason: "inflate-error" }]);
  });
});
