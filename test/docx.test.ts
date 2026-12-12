/** Tests for .docx extraction. */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

/** Wrap paragraph XML in a minimal document part and build a docx archive. */
function docx(body: string, method: 0 | 8 = 8): Buffer {
  return buildZip([
    { name: "word/document.xml", content: `<w:document><w:body>${body}</w:body></w:document>`, method },
  ]);
}

describe("docx", () => {
  it("reads a paragraph from a deflated document part", () => {
    expect(extractOoxmlText(docx("<w:p><w:r><w:t>Hello court</w:t></w:r></w:p>"), "docx")).toBe("Hello court");
  });

  it("reads a stored document part", () => {
    expect(extractOoxmlText(docx("<w:p><w:r><w:t>Stored</w:t></w:r></w:p>", 0), "docx")).toBe("Stored");
  });

  it("joins runs inside a word without inserting spaces", () => {
    const body = "<w:p><w:r><w:t>Hel</w:t></w:r><w:r><w:t>lo wor</w:t></w:r><w:r><w:t>ld</w:t></w:r></w:p>";
    expect(extractOoxmlText(docx(body), "docx")).toBe("Hello world");
  });

  it("puts each paragraph on its own line and keeps blank paragraphs as one blank line", () => {
    const body = "<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p/><w:p><w:r><w:t>Two</w:t></w:r></w:p>";
    expect(extractOoxmlText(docx(body), "docx")).toBe("One\n\nTwo");
  });

  it("keeps self-closing paragraphs written with a space before the slash", () => {
    const body = "<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p /><w:p><w:r><w:t>B</w:t></w:r></w:p>";
    expect(extractOoxmlText(docx(body), "docx")).toBe("A\n\nB");
  });

  it("turns tabs and line breaks into whitespace", () => {
    const body = '<w:p><w:r><w:t>a</w:t><w:tab/><w:t xml:space="preserve"> b</w:t><w:br/><w:t>c</w:t><w:cr/><w:t>d</w:t></w:r></w:p>';
    expect(extractOoxmlText(docx(body), "docx")).toBe("a\t b\nc\nd");
  });

  it("does not confuse <w:tab/> with <w:t>, or <w:br> with longer names", () => {
    const body = "<w:p><w:r><w:tab/><w:break>x</w:break></w:r></w:p>";
    expect(extractOoxmlText(docx(body), "docx")).toBe("\t");
  });

  it("decodes entities once, so &amp;lt; stays &lt;", () => {
    const body = "<w:p><w:r><w:t>Tom &amp; Jerry &amp;lt; &quot;q&quot; &apos;a&apos; &#65;&#x42; &lt;b&gt;</w:t></w:r></w:p>";
    expect(extractOoxmlText(docx(body), "docx")).toBe("Tom & Jerry &lt; \"q\" 'a' AB <b>");
  });

  it("leaves unknown and invalid entities as written", () => {
    const body = "<w:p><w:r><w:t>&nbsp; &#1114112; &#xD800; &#xZZ;</w:t></w:r></w:p>";
    expect(extractOoxmlText(docx(body), "docx")).toBe("&nbsp; &#1114112; &#xD800; &#xZZ;");
  });

  it("ignores other parts of the archive", () => {
    const zip = buildZip([
      { name: "word/styles.xml", content: "<w:p><w:r><w:t>not me</w:t></w:r></w:p>" },
      { name: "word/document.xml", content: "<w:p><w:r><w:t>me</w:t></w:r></w:p>" },
    ]);
    expect(extractOoxmlText(zip, "docx")).toBe("me");
  });

  it("returns empty text when the archive has no document part", () => {
    expect(extractOoxml(buildZip([{ name: "other.xml", content: "x" }]), "docx")).toEqual({
      text: "",
      truncated: false,
      entryLimitReached: false,
      skippedEntries: [],
      emptyReason: "no-text-parts",
    });
  });
});

describe("docx edge cases", () => {
  it("returns empty text for a document part with no paragraphs", () => {
    expect(extractOoxmlText(docx(""), "docx")).toBe("");
  });
});
