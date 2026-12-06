/**
 * Tests for text that is not content: XML comments in any part, and Word text a
 * reviewer deleted or moved away. Includes linear-time checks for hostile input.
 */
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { extractOoxmlText } from "../src/index.js";
import { removeElements, stripComments } from "../src/xml.js";
import { buildZip } from "./helpers/zip.js";

/** Milliseconds `fn` takes to run once. */
function timed(fn: () => unknown): number {
  const start = performance.now();
  fn();
  return performance.now() - start;
}

/** A docx whose body XML is `body`. */
function docx(body: string): string {
  return extractOoxmlText(buildZip([{ name: "word/document.xml", content: `<w:body>${body}</w:body>` }]), "docx");
}

/** A run of ordinary text. */
function run(text: string): string {
  return `<w:r><w:t>${text}</w:t></w:r>`;
}

describe("stripComments", () => {
  it("returns text without comments unchanged", () => {
    expect(stripComments("<a>x</a>")).toBe("<a>x</a>");
  });

  it("removes every comment, including adjacent ones and ones that look like tags", () => {
    expect(stripComments("a<!-- one -->b<!-- <w:t>two</w:t> --><!---->c")).toBe("abc");
  });

  it("ends a comment at the first end marker", () => {
    expect(stripComments("a<!-- <!-- x -->b-->c")).toBe("ab-->c");
  });

  it("removes everything after a comment that never ends", () => {
    expect(stripComments("keep<!-- gone <w:t>x</w:t>")).toBe("keep");
  });

  it("does not treat <!--> as a complete comment", () => {
    expect(stripComments("a<!-->b-->c")).toBe("ac");
  });
});

describe("removeElements", () => {
  it("removes closed and self-closing elements and keeps the text around them", () => {
    expect(removeElements("a<x>1</x>b<x/>c<x y='1'>2</x>d", "x")).toBe("abcd");
  });

  it("leaves a similarly named tag and a start tag with no end tag in place", () => {
    expect(removeElements("<xy>1</xy><x>2", "x")).toBe("<xy>1</xy><x>2");
  });

  it("returns the text unchanged when the element is absent", () => {
    expect(removeElements("<a/>", "x")).toBe("<a/>");
  });
});

describe("comments in parts", () => {
  it("drops a comment inside a paragraph and inside a text run", () => {
    expect(docx(`<w:p>${run("before")}<!-- <w:t>Hidden</w:t> -->${run("after")}</w:p>`)).toBe("beforeafter");
    expect(docx("<w:p><w:r><w:t>a<!-- zz -->b</w:t></w:r></w:p>")).toBe("ab");
  });

  it("drops comments in worksheets, shared strings and slides", () => {
    const xlsx = buildZip([
      { name: "xl/sharedStrings.xml", content: "<sst><!-- <si><t>NO</t></si> --><si><t>yes</t></si></sst>" },
      { name: "xl/worksheets/sheet1.xml", content: '<row><!-- <c t="inlineStr"><is><t>NO</t></is></c> --><c t="s"><v>0</v></c></row>' },
    ]);
    expect(extractOoxmlText(xlsx, "xlsx")).toBe("yes");
    const pptx = buildZip([{ name: "ppt/slides/slide1.xml", content: "<a:p><a:r><a:t>shown</a:t></a:r><!-- <a:t>NO</a:t> --></a:p>" }]);
    expect(extractOoxmlText(pptx, "pptx")).toBe("shown");
  });

  it("drops the unreadable tail of a part with an unterminated comment", () => {
    expect(docx(`<w:p>${run("kept")}</w:p><!-- ${"<w:p>" + run("lost") + "</w:p>"}`)).toBe("kept");
  });
});

describe("tracked changes in Word text", () => {
  it("keeps inserted text and drops deleted text, including text written as w:t", () => {
    const body =
      "<w:p>" +
      run("Keep. ") +
      `<w:ins w:id="1">${run("Added. ")}</w:ins>` +
      `<w:del w:id="2"><w:r><w:delText>Old. </w:delText></w:r>${run("Struck.")}</w:del>` +
      run("End.") +
      "</w:p>";
    expect(docx(body)).toBe("Keep. Added. End.");
  });

  it("drops text moved away and keeps text moved in", () => {
    const body = `<w:p><w:moveFrom w:id="1">${run("from")}</w:moveFrom><w:moveTo w:id="2">${run("to")}</w:moveTo></w:p>`;
    expect(docx(body)).toBe("to");
  });

  it("is not thrown off by the self-closing deleted-paragraph-mark marker or by w:delText", () => {
    const body = `<w:p><w:pPr><w:rPr><w:del w:id="1"/></w:rPr></w:pPr>${run("a")}</w:p><w:p><w:r><w:delText>x</w:delText></w:r>${run("b")}</w:p>`;
    expect(docx(body)).toBe("a\nb");
  });

  it("leaves a deletion that is never closed alone, as it cannot tell where it ends", () => {
    expect(docx(`<w:p><w:del w:id="1">${run("kept")}</w:p>`)).toBe("kept");
  });

  it("applies to Word text only, not to a worksheet cell or a slide that happens to use the tag name", () => {
    const xlsx = buildZip([{ name: "xl/worksheets/sheet1.xml", content: '<row><c t="inlineStr"><is><t>a</t></is></c></row><del>x</del>' }]);
    expect(extractOoxmlText(xlsx, "xlsx")).toBe("a");
  });
});

describe("real file: tracked.docx written by python-docx", () => {
  it("reads it as if the changes were accepted, without the comment's text", () => {
    const bytes = readFileSync(fileURLToPath(new URL("./fixtures/tracked.docx", import.meta.url)));
    expect(extractOoxmlText(bytes, "docx")).toBe("Keep this. Added. The end.");
  });
});

describe("hostile input", () => {
  const n = 200_000;

  it("handles many comments, and many that never end, in linear time", () => {
    expect(timed(() => docx("<!-- x -->".repeat(n) + "<w:p>" + run("a") + "</w:p>"))).toBeLessThan(2000);
    expect(timed(() => docx("<!--".repeat(n)))).toBeLessThan(2000);
    expect(timed(() => docx("<!-->".repeat(n) + "-->"))).toBeLessThan(2000);
  });

  it("handles many deleted runs, and many deletions that never end, in linear time", () => {
    expect(timed(() => docx(`<w:p>${"<w:del>x</w:del>".repeat(n)}${run("a")}</w:p>`))).toBeLessThan(2000);
    expect(timed(() => docx(`<w:p>${"<w:del>".repeat(n)}${run("a")}</w:p>`))).toBeLessThan(2000);
    expect(timed(() => docx(`<w:p>${"<w:moveFrom ".repeat(n)}</w:p>`))).toBeLessThan(2000);
  });
});
