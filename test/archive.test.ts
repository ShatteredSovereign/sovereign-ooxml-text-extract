/** Tests for archive structure handling and API errors. */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText, type OoxmlFormat } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

const DOC = "<w:p><w:r><w:t>content</w:t></w:r></w:p>";

describe("archive structure", () => {
  it("reads an archive without a central directory by walking local headers", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC, method: 8 }], { central: false });
    expect(extractOoxmlText(zip, "docx")).toBe("content");
  });

  it("stops walking local headers at truncated data", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }], { central: false });
    expect(extractOoxmlText(zip.subarray(0, zip.length - 5), "docx")).toBe("");
  });

  it("finds the end record when the archive has a trailing comment", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    const withComment = Buffer.concat([zip, Buffer.from("trailing comment")]);
    // The end record is no longer at the very end, but is still within the search window.
    expect(extractOoxmlText(withComment, "docx")).toBe("content");
  });

  it("returns empty text for input that is not a zip archive", () => {
    expect(extractOoxmlText(Buffer.from("this is not a zip file at all"), "docx")).toBe("");
    expect(extractOoxmlText(new Uint8Array(0), "docx")).toBe("");
    expect(extractOoxmlText(Buffer.alloc(10), "docx")).toBe("");
  });

  it("stops reading the central directory at a bad signature", () => {
    const zip = buildZip([
      { name: "word/other.xml", content: "x" },
      { name: "word/document.xml", content: DOC },
    ]);
    const first = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
    const second = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]), first + 1);
    zip.writeUInt32LE(0, second); // corrupt the second central header
    expect(extractOoxmlText(zip, "docx")).toBe("");
    expect(extractOoxml(zip, "docx")).toMatchObject({ text: "", directoryIncomplete: true });
    expect(extractOoxml(zip, "docx")).not.toHaveProperty("emptyReason");
  });

  it("accepts a plain Uint8Array", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    expect(extractOoxmlText(new Uint8Array(zip), "docx")).toBe("content");
  });

  it("collapses runs of blank lines across parts", () => {
    const zip = buildZip([
      { name: "ppt/slides/slide1.xml", content: "<p:sld><a:p/><a:p/><a:p/><a:p/></p:sld>" },
      { name: "ppt/slides/slide2.xml", content: "<p:sld><a:p><a:r><a:t>x</a:t></a:r></a:p></p:sld>" },
    ]);
    expect(extractOoxmlText(zip, "pptx")).toBe("x");
  });
});

describe("API errors", () => {
  it("throws a TypeError for an unsupported format", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    expect(() => extractOoxml(zip, "odt" as OoxmlFormat)).toThrow(TypeError);
    expect(() => extractOoxml(zip, "odt" as OoxmlFormat)).toThrow(/Unsupported format "odt"/);
  });
});

describe("hostile offsets", () => {
  it("skips an entry whose local header offset lies outside the archive", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC }]);
    const centralStart = zip.length - 22 - 46 - "word/document.xml".length;
    zip.writeUInt32LE(zip.length + 100, centralStart + 42);
    expect(extractOoxml(zip, "docx")).toMatchObject({
      text: "",
      skippedEntries: [{ name: "word/document.xml", reason: "inflate-error" }],
    });
  });
});

describe("data descriptors", () => {
  it("uses the sizes from the central directory when local headers declare zero", () => {
    const zip = buildZip([{ name: "word/document.xml", content: DOC, method: 8 }]);
    zip.writeUInt32LE(0, 18); // local compressed size
    zip.writeUInt32LE(0, 22); // local uncompressed size
    expect(extractOoxmlText(zip, "docx")).toBe("content");
  });
});
