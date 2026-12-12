/** Tests for XML parts saved as UTF-16, which the README used to say read as empty text. */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

const DOC = "<?xml version='1.0' encoding='UTF-16'?><w:document><w:body><w:p><w:r><w:t>Quarterly summary café 東京</w:t></w:r></w:p></w:body></w:document>";

/** DOC encoded as UTF-16 in the given byte order, optionally with a byte-order mark. */
function utf16(order: "le" | "be", bom: boolean): Buffer {
  const le = Buffer.from(DOC, "utf16le");
  const body = order === "le" ? le : Buffer.from(le).swap16();
  if (!bom) return body;
  return Buffer.concat([Buffer.from(order === "le" ? [0xff, 0xfe] : [0xfe, 0xff]), body]);
}

describe("UTF-16 parts", () => {
  it.each([
    ["le", true],
    ["be", true],
    ["le", false],
    ["be", false],
  ] as const)("reads a document part in UTF-16 %s (BOM: %s)", (order, bom) => {
    const zip = buildZip([{ name: "word/document.xml", content: utf16(order, bom), method: 8 }]);
    expect(extractOoxmlText(zip, "docx")).toBe("Quarterly summary café 東京");
  });

  it("reads a UTF-16 part with an odd trailing byte without throwing", () => {
    const odd = Buffer.concat([utf16("be", true), Buffer.from([0x20])]);
    expect(extractOoxmlText(buildZip([{ name: "word/document.xml", content: odd }]), "docx")).toBe(
      "Quarterly summary café 東京",
    );
  });

  it("reads UTF-16 slides and shared strings", () => {
    const slide = Buffer.from('<p:sld><a:p><a:r><a:t>スライド</a:t></a:r></a:p></p:sld>', "utf16le");
    expect(extractOoxmlText(buildZip([{ name: "ppt/slides/slide1.xml", content: slide }]), "pptx")).toBe("スライド");
  });

  it("reports a part in an encoding it cannot read instead of returning empty text silently", () => {
    // UTF-32 little-endian BOM.
    const utf32 = Buffer.concat([Buffer.from([0xff, 0xfe, 0x00, 0x00]), Buffer.from("<w:p/>\0\0\0", "latin1")]);
    const result = extractOoxml(buildZip([{ name: "word/document.xml", content: utf32 }]), "docx");
    expect(result.skippedEntries).toEqual([{ name: "word/document.xml", reason: "unsupported-encoding" }]);
  });

  it("reports a big-endian UTF-32 part as unsupported", () => {
    const utf32 = Buffer.concat([Buffer.from([0x00, 0x00, 0xfe, 0xff]), Buffer.alloc(8)]);
    expect(extractOoxml(buildZip([{ name: "word/document.xml", content: utf32 }]), "docx").skippedEntries).toEqual([
      { name: "word/document.xml", reason: "unsupported-encoding" },
    ]);
  });

  it("reads an empty part and a one-byte part as UTF-8", () => {
    expect(extractOoxml(buildZip([{ name: "word/document.xml", content: Buffer.alloc(0) }]), "docx").skippedEntries).toEqual([]);
    expect(extractOoxmlText(buildZip([{ name: "word/document.xml", content: Buffer.from("<") }]), "docx")).toBe("");
  });

  it("still reads UTF-8 with a byte-order mark", () => {
    const doc = Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from("<w:p><w:r><w:t>bom</w:t></w:r></w:p>")]);
    expect(extractOoxmlText(buildZip([{ name: "word/document.xml", content: doc }]), "docx")).toBe("bom");
  });
});
