/** Hostile and truncated central-directory layouts that must stay in bounds. */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { listEntries } from "../src/zip.js";
import { buildZip } from "./helpers/zip.js";

const DOC = "<w:p><w:r><w:t>content</w:t></w:r></w:p>";
const EOCD_BYTES = 22;
const CENTRAL_BYTES = 46;

/** End-of-central-directory offset for archives built by {@link buildZip}. */
function eocdOffset(zip: Buffer): number {
  return zip.length - EOCD_BYTES;
}

/** Central-directory start declared by the end record. */
function directoryOffset(zip: Buffer): number {
  return zip.readUInt32LE(eocdOffset(zip) + 16);
}

/** Two-part archive whose second entry holds the document text. */
function twoPartZip(): Buffer {
  return buildZip([
    { name: "word/other.xml", content: "x" },
    { name: "word/document.xml", content: DOC },
  ]);
}

/** Byte length of the first central-directory record. */
function firstRecordBytes(zip: Buffer): number {
  const start = directoryOffset(zip);
  return CENTRAL_BYTES + zip.readUInt16LE(start + 28);
}

/** Entry names currently listed for `zip`. */
function names(zip: Buffer): string[] {
  return listEntries(zip).map((entry) => entry.name);
}

describe("central directory record bounds", () => {
  it("reads a record that carries extra and comment bytes inside the directory", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    const start = directoryOffset(zip);
    const nameLength = zip.readUInt16LE(start + 28);
    const extra = Buffer.from("EX");
    const comment = Buffer.from("CMT");
    const record = Buffer.concat([
      zip.subarray(start, start + CENTRAL_BYTES + nameLength),
      extra,
      comment,
    ]);
    record.writeUInt16LE(extra.length, 30);
    record.writeUInt16LE(comment.length, 32);
    const eocd = Buffer.from(zip.subarray(eocdOffset(zip)));
    eocd.writeUInt32LE(record.length, 12);
    const rebuilt = Buffer.concat([zip.subarray(0, start), record, eocd]);
    expect(extractOoxmlText(rebuilt, "docx")).toBe("content");
  });

  it("does not accept a second record whose extra field extends past the directory", () => {
    const zip = twoPartZip();
    const second = directoryOffset(zip) + firstRecordBytes(zip);
    zip.writeUInt16LE(32, second + 30);
    expect(names(zip)).toEqual(["word/other.xml"]);
    expect(extractOoxml(zip, "docx")).toMatchObject({ text: "", directoryIncomplete: true });
  });

  it("does not accept a second record whose comment extends past the directory", () => {
    const zip = twoPartZip();
    const second = directoryOffset(zip) + firstRecordBytes(zip);
    zip.writeUInt16LE(32, second + 32);
    expect(names(zip)).toEqual(["word/other.xml"]);
    expect(extractOoxml(zip, "docx")).toMatchObject({ text: "", directoryIncomplete: true });
  });

  it("stops at the declared directory size instead of walking into later records", () => {
    const zip = twoPartZip();
    zip.writeUInt32LE(firstRecordBytes(zip), eocdOffset(zip) + 12);
    expect(names(zip)).toEqual(["word/other.xml"]);
    expect(extractOoxml(zip, "docx")).toMatchObject({ text: "", directoryIncomplete: true });
  });

  it("falls back to local headers when the first directory record overruns the directory", () => {
    const zip = twoPartZip();
    zip.writeUInt16LE(64, directoryOffset(zip) + 30);
    expect(extractOoxml(zip, "docx")).toMatchObject({ text: "content", directoryIncomplete: true });
  });

  it("lists no entries for a central-directory-only archive whose extra field is truncated", () => {
    const name = Buffer.from("word/document.xml");
    const directory = Buffer.alloc(CENTRAL_BYTES + name.length + 2);
    directory.writeUInt32LE(0x02014b50, 0);
    directory.writeUInt16LE(name.length, 28);
    directory.writeUInt16LE(40, 30);
    name.copy(directory, CENTRAL_BYTES);
    const eocd = Buffer.alloc(EOCD_BYTES);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(1, 10);
    eocd.writeUInt32LE(directory.length, 12);
    eocd.writeUInt32LE(0, 16);
    const malformed = Buffer.concat([directory, eocd]);
    expect(names(malformed)).toEqual([]);
    expect(extractOoxml(malformed, "docx").text).toBe("");
  });

  it("lists no entries when extra and comment lengths are the 16-bit maximum and local headers are gone", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    const start = directoryOffset(zip);
    zip.writeUInt16LE(0xffff, start + 30);
    zip.writeUInt16LE(0xffff, start + 32);
    zip.writeUInt32LE(0, 0);
    expect(names(zip)).toEqual([]);
  });
});

describe("central directory span", () => {
  it("does not trust a directory that starts after the end record", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    const name = Buffer.from("word/document.xml");
    const trailing = Buffer.alloc(CENTRAL_BYTES + name.length);
    trailing.writeUInt32LE(0x02014b50, 0);
    trailing.writeUInt16LE(name.length, 28);
    trailing.writeUInt32LE(DOC.length, 20);
    trailing.writeUInt32LE(DOC.length, 24);
    name.copy(trailing, CENTRAL_BYTES);
    const hosted = Buffer.concat([zip, trailing]);
    hosted.writeUInt32LE(zip.length, eocdOffset(zip) + 16);
    hosted.writeUInt32LE(trailing.length, eocdOffset(zip) + 12);
    hosted.writeUInt32LE(0, 0);
    expect(names(hosted)).toEqual([]);
  });

  it("does not trust a directory size that runs past the end record", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    zip.writeUInt32LE(zip.readUInt32LE(eocdOffset(zip) + 12) + 8, eocdOffset(zip) + 12);
    zip.writeUInt32LE(0, 0);
    expect(names(zip)).toEqual([]);
  });

  it("does not trust ZIP64 sentinel counts, sizes and offsets", () => {
    const count = buildZip([{ name: "word/document.xml", content: DOC }]);
    count.writeUInt16LE(0xffff, eocdOffset(count) + 10);
    count.writeUInt32LE(0, 0);
    expect(names(count)).toEqual([]);

    const size = buildZip([{ name: "word/document.xml", content: DOC }]);
    size.writeUInt32LE(0xffffffff, eocdOffset(size) + 12);
    size.writeUInt32LE(0, 0);
    expect(names(size)).toEqual([]);

    const offset = buildZip([{ name: "word/document.xml", content: DOC }]);
    offset.writeUInt32LE(0xffffffff, eocdOffset(offset) + 16);
    offset.writeUInt32LE(0, 0);
    expect(names(offset)).toEqual([]);
  });
});

describe("incomplete central directory", () => {
  it("records a bad later central header instead of dropping the rest of the directory silently", () => {
    const zip = twoPartZip();
    const second = directoryOffset(zip) + firstRecordBytes(zip);
    zip.writeUInt32LE(0, second);
    const result = extractOoxml(zip, "docx", { review: true });
    expect(names(zip)).toEqual(["word/other.xml"]);
    expect(result).toMatchObject({ text: "", directoryIncomplete: true });
    expect(result).not.toHaveProperty("emptyReason");
    expect(result.review?.tier).toBe("review_required");
    expect(result.review?.flags.map((flag) => flag.code)).toContain("directory_incomplete");
  });

  it("does not report a clean review when a bad later header drops entries after a readable first part", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: DOC },
      { name: "word/header1.xml", content: "<w:p><w:r><w:t>lost</w:t></w:r></w:p>" },
    ]);
    zip.writeUInt32LE(0, directoryOffset(zip) + firstRecordBytes(zip));
    const result = extractOoxml(zip, "docx", { review: true });
    const calls: unknown[] = [];
    expect(names(zip)).toEqual(["word/document.xml"]);
    expect(extractOoxmlText(zip, "docx", { onIncomplete: (extraction) => calls.push(extraction) })).toBe("content");
    expect(result).toMatchObject({ text: "content", directoryIncomplete: true });
    expect(result.review?.tier).toBe("review_required");
    expect(result.review?.flags.map((flag) => flag.code)).toContain("directory_incomplete");
    expect(calls).toHaveLength(1);
    expect(calls[0]).toMatchObject({ directoryIncomplete: true });
  });

  it("does not report a clean review when a bad later header drops a later worksheet", () => {
    const zip = buildZip([
      { name: "xl/worksheets/sheet1.xml", content: "<worksheet><sheetData><row><c><v>1</v></c></row></sheetData></worksheet>" },
      { name: "xl/worksheets/sheet2.xml", content: "<worksheet><sheetData><row><c><v>2</v></c></row></sheetData></worksheet>" },
    ]);
    zip.writeUInt32LE(0, directoryOffset(zip) + firstRecordBytes(zip));
    const result = extractOoxml(zip, "xlsx", { review: true });
    expect(names(zip)).toEqual(["xl/worksheets/sheet1.xml"]);
    expect(result).toMatchObject({ text: "1", directoryIncomplete: true });
    expect(result.review?.tier).toBe("review_required");
    expect(result.review?.flags.map((flag) => flag.code)).toContain("directory_incomplete");
  });

  it("records a later record skipped by an extra field that stays inside the directory", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: DOC },
      { name: "word/header1.xml", content: "<w:p><w:r><w:t>lost</w:t></w:r></w:p>" },
    ]);
    const start = directoryOffset(zip);
    const firstBytes = firstRecordBytes(zip);
    const directorySize = zip.readUInt32LE(eocdOffset(zip) + 12);
    zip.writeUInt16LE(directorySize - firstBytes, start + 30);
    const result = extractOoxml(zip, "docx", { review: true });
    expect(names(zip)).toEqual(["word/document.xml"]);
    expect(result).toMatchObject({ text: "content", directoryIncomplete: true });
    expect(result.review?.tier).toBe("review_required");
  });

  it("records a declared entry count that stops before the directory ends", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: DOC },
      { name: "word/header1.xml", content: "<w:p><w:r><w:t>lost</w:t></w:r></w:p>" },
    ]);
    zip.writeUInt16LE(1, eocdOffset(zip) + 10);
    const result = extractOoxml(zip, "docx", { review: true });
    expect(names(zip)).toEqual(["word/document.xml"]);
    expect(result).toMatchObject({ text: "content", directoryIncomplete: true });
    expect(result.review?.tier).toBe("review_required");
  });

  it("records a truncated central-directory name instead of treating the archive as having no text parts", () => {
    const directory = Buffer.alloc(CENTRAL_BYTES + 4);
    directory.writeUInt32LE(0x02014b50, 0);
    directory.writeUInt16LE(40, 28);
    const eocd = Buffer.alloc(EOCD_BYTES);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(1, 10);
    eocd.writeUInt32LE(directory.length, 12);
    const malformed = Buffer.concat([directory, eocd]);
    expect(extractOoxml(malformed, "docx")).toMatchObject({ text: "", directoryIncomplete: true });
    expect(extractOoxml(malformed, "docx")).not.toHaveProperty("emptyReason");
  });

  it("calls onIncomplete when the central directory walk stops early", () => {
    const zip = twoPartZip();
    zip.writeUInt32LE(0, directoryOffset(zip) + firstRecordBytes(zip));
    const calls: unknown[] = [];
    expect(extractOoxmlText(zip, "docx", { onIncomplete: (result) => calls.push(result) })).toBe("");
    expect(calls).toHaveLength(1);
    expect(calls[0]).toMatchObject({ directoryIncomplete: true });
  });

  it("does not mark a complete directory as incomplete", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    expect(extractOoxml(zip, "docx")).not.toHaveProperty("directoryIncomplete");
  });
});

describe("central directory local-header offsets", () => {
  it("skips an entry whose local header offset does not point at a local header", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    zip.writeUInt32LE(directoryOffset(zip), directoryOffset(zip) + 42);
    expect(listEntries(zip)[0]?.dataStart).toBeGreaterThan(zip.length);
    expect(extractOoxml(zip, "docx")).toMatchObject({
      text: "",
      skippedEntries: [{ name: "word/document.xml", reason: "inflate-error" }],
    });
  });

  it("skips an entry whose local name and extra lengths run past the archive", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    zip.writeUInt16LE(0xffff, 26);
    zip.writeUInt16LE(0xffff, 28);
    expect(listEntries(zip)[0]?.dataStart).toBeGreaterThan(zip.length);
    expect(extractOoxml(zip, "docx")).toMatchObject({
      text: "",
      skippedEntries: [{ name: "word/document.xml", reason: "inflate-error" }],
    });
  });
});
