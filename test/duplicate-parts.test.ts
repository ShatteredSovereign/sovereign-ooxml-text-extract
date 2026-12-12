/** Tests for archives that list the same text part more than once. */
import { describe, expect, it } from "vitest";
import { extractOoxml } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

const doc = (t: string): string => "<w:p><w:r><w:t>" + t + "</w:t></w:r></w:p>";

describe("duplicate part names", () => {
  it("reads only the first word/document.xml and lists the later copy as a duplicate", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: doc("first") },
      { name: "word/document.xml", content: doc("second") },
    ]);
    expect(extractOoxml(zip, "docx")).toMatchObject({
      text: "first",
      skippedEntries: [{ name: "word/document.xml", reason: "duplicate" }],
    });
  });

  it("does not let duplicates use up the entry limit", () => {
    const slides = [
      { name: "ppt/slides/slide1.xml", content: "<a:p><a:r><a:t>one</a:t></a:r></a:p>" },
      { name: "ppt/slides/slide1.xml", content: "<a:p><a:r><a:t>copy</a:t></a:r></a:p>" },
      { name: "ppt/slides/slide2.xml", content: "<a:p><a:r><a:t>two</a:t></a:r></a:p>" },
    ];
    const result = extractOoxml(buildZip(slides), "pptx", { maxEntries: 2 });
    expect(result.text).toBe("one\ntwo");
    expect(result.entryLimitReached).toBe(false);
  });

  it("keeps the first shared-strings table", () => {
    const zip = buildZip([
      { name: "xl/sharedStrings.xml", content: "<sst><si><t>first</t></si></sst>" },
      { name: "xl/sharedStrings.xml", content: "<sst><si><t>second</t></si></sst>" },
      { name: "xl/worksheets/sheet1.xml", content: '<row><c t="s"><v>0</v></c></row>' },
    ]);
    expect(extractOoxml(zip, "xlsx").text).toBe("first");
  });
});

describe("duplicate part names when the first copy cannot be read", () => {
  it("reads a later copy when the first copy is corrupt", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: "x", method: 8, rawData: Buffer.from([0xff, 0xff, 0xff, 0xff]) },
      { name: "word/document.xml", content: doc("second") },
    ]);
    expect(extractOoxml(zip, "docx")).toMatchObject({
      text: "second",
      skippedEntries: [{ name: "word/document.xml", reason: "inflate-error" }],
    });
  });
});
