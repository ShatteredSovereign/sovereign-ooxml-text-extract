/** Fail-closed handling of unsafe ZIP names, Unix special files, and leftover hostile XML. */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { isNonRegularEntry, isUnsafeEntryName } from "../src/zipSafety.js";
import { buildZip } from "./helpers/zip.js";

const DOC = (text: string): string =>
  `<w:document><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`;
const SHEET = (text: string): string =>
  `<worksheet><sheetData><row><c t="inlineStr"><is><t>${text}</t></is></c></row></sheetData></worksheet>`;
const SLIDE = (text: string): string => `<a:p><a:r><a:t>${text}</a:t></a:r></a:p>`;

const UNIX = 0x0314;
const unixMode = (mode: number): number => (mode << 16) >>> 0;

describe("zipSafety helpers", () => {
  it.each([
    "word/document.xml\0.txt",
    "word\\document.xml",
    "/word/document.xml",
    "C:/word/document.xml",
    "C:\\word\\document.xml",
    "../word/document.xml",
    "word/../word/document.xml",
    "",
    "//server/share/word/document.xml",
    "word/%2e%2e/document.xml",
    "word/..%2f../document.xml",
  ])("treats %j as an unsafe entry name", (name) => {
    expect(isUnsafeEntryName(name)).toBe(true);
  });

  it("treats invalid percent-encoding as the raw name", () => {
    expect(isUnsafeEntryName("word/%ZZ/document.xml")).toBe(false);
  });

  it("accepts a plain relative Office part name", () => {
    expect(isUnsafeEntryName("word/document.xml")).toBe(false);
    expect(isUnsafeEntryName("xl/worksheets/sheet1.xml")).toBe(false);
  });

  it("treats directory names and non-regular Unix modes as non-regular", () => {
    expect(isNonRegularEntry("word/document.xml/", 0)).toBe(true);
    expect(isNonRegularEntry("word\\document.xml\\", 0)).toBe(true);
    expect(isNonRegularEntry("word/document.xml", unixMode(0o120777))).toBe(true);
    expect(isNonRegularEntry("word/document.xml", unixMode(0o010644))).toBe(true);
    expect(isNonRegularEntry("word/document.xml", unixMode(0o040755))).toBe(true);
    expect(isNonRegularEntry("word/document.xml", unixMode(0o140644))).toBe(true);
    expect(isNonRegularEntry("word/document.xml", unixMode(0o020644))).toBe(true);
    expect(isNonRegularEntry("word/document.xml", unixMode(0o060644))).toBe(true);
  });

  it("treats mode 0 and a regular-file Unix mode as readable", () => {
    expect(isNonRegularEntry("word/document.xml", 0)).toBe(false);
    expect(isNonRegularEntry("word/document.xml", unixMode(0o100644))).toBe(false);
  });
});

describe("unsafe ZIP entry names", () => {
  it("does not read an xlsx worksheet whose name hides a null byte", () => {
    const zip = buildZip([
      { name: "xl/worksheets/sheet1.xml\0evil.xml", content: SHEET("EVIL") },
      { name: "xl/worksheets/sheet2.xml", content: SHEET("good") },
    ]);
    const result = extractOoxml(zip, "xlsx");
    expect(result.text).toBe("good");
    expect(result.text).not.toContain("EVIL");
    expect(result.skippedEntries).toEqual([{ name: "xl/worksheets/sheet1.xml\0evil.xml", reason: "unsafe-entry" }]);
  });

  it.each([
    "../word/document.xml",
    "/word/document.xml",
    "C:/word/document.xml",
    "word\\document.xml",
    "word/document.xml\0",
    "word/../word/document.xml",
  ])("never extracts payload from traversal-style name %j", (name) => {
    const zip = buildZip([
      { name, content: DOC("EVIL") },
      { name: "word/document.xml", content: DOC("good") },
    ]);
    expect(extractOoxmlText(zip, "docx")).toBe("good");
  });
});

describe("symlinks and special ZIP modes", () => {
  it.each([
    ["symlink", 0o120777],
    ["fifo", 0o010644],
    ["directory", 0o040755],
    ["socket", 0o140644],
    ["char device", 0o020644],
    ["block device", 0o060644],
  ] as const)("skips a %s document part instead of reading its payload", (_label, mode) => {
    const zip = buildZip([
      { name: "word/document.xml", content: DOC("SECRET"), versionMadeBy: UNIX, externalAttr: unixMode(mode) },
    ]);
    expect(extractOoxml(zip, "docx")).toMatchObject({
      text: "",
      skippedEntries: [{ name: "word/document.xml", reason: "unsafe-entry" }],
    });
  });

  it("skips a symlink worksheet and a symlink slide", () => {
    const xlsx = buildZip([
      { name: "xl/worksheets/sheet1.xml", content: SHEET("SYM"), versionMadeBy: UNIX, externalAttr: unixMode(0o120777) },
    ]);
    expect(extractOoxml(xlsx, "xlsx").skippedEntries).toEqual([
      { name: "xl/worksheets/sheet1.xml", reason: "unsafe-entry" },
    ]);
    const pptx = buildZip([
      { name: "ppt/slides/slide1.xml", content: SLIDE("SYM"), versionMadeBy: UNIX, externalAttr: unixMode(0o120777) },
    ]);
    expect(extractOoxml(pptx, "pptx").skippedEntries).toEqual([
      { name: "ppt/slides/slide1.xml", reason: "unsafe-entry" },
    ]);
  });

  it("still reads a regular Unix file mode", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: DOC("ok"), versionMadeBy: UNIX, externalAttr: unixMode(0o100644) },
    ]);
    expect(extractOoxmlText(zip, "docx")).toBe("ok");
  });
});

describe("XML entity and truncated payload leftovers", () => {
  it("does not resolve an external parameter entity or an external DTD", () => {
    const param =
      '<?xml version="1.0"?><!DOCTYPE w [<!ENTITY % dtd SYSTEM "file:///etc/passwd"> %dtd;]>' + DOC("ok");
    expect(extractOoxmlText(buildZip([{ name: "word/document.xml", content: param }]), "docx")).toBe("ok");
    const external = '<?xml version="1.0"?><!DOCTYPE w SYSTEM "http://127.0.0.1:9/evil.dtd">' + DOC("ok");
    expect(extractOoxmlText(buildZip([{ name: "word/document.xml", content: external }]), "docx")).toBe("ok");
  });

  it("returns empty text for a truncated XML part and a truncated ZIP", () => {
    expect(extractOoxmlText(buildZip([{ name: "word/document.xml", content: "<w:p><w:r><w:t>cut" }]), "docx")).toBe("");
    const zip = buildZip([{ name: "word/document.xml", content: DOC("cut") }]);
    expect(extractOoxml(zip.subarray(0, 20), "docx").text).toBe("");
  });
});
