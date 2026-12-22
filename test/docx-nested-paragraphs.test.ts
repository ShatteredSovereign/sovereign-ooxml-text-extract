/** Tests for Word paragraphs that contain other paragraphs (text boxes) and markup-compatibility alternatives. */
import { describe, expect, it } from "vitest";
import { extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

/** Extract docx text from one document.xml body. */
function text(body: string): string {
  return extractOoxmlText(buildZip([{ name: "word/document.xml", content: "<w:document><w:body>" + body + "</w:body></w:document>", method: 8 }]), "docx");
}

const run = (t: string): string => "<w:r><w:t>" + t + "</w:t></w:r>";
const para = (inner: string): string => "<w:p>" + inner + "</w:p>";
const textbox = (inner: string): string =>
  "<w:r><w:drawing><wps:wsp><wps:txbx><w:txbxContent>" + inner + "</w:txbxContent></wps:txbx></wps:wsp></w:drawing></w:r>";

describe("text boxes inside a paragraph", () => {
  it("keeps the paragraph text that follows a text box", () => {
    expect(text(para(run("Before box ") + textbox(para(run("Box text"))) + run(" after box")) + para(run("next")))).toBe(
      "Before box \nBox text\n after box\nnext",
    );
  });

  it("puts each text box paragraph on its own line, so neighbouring boxes do not run together", () => {
    expect(text(para(textbox(para(run("one")) + para(run("two"))) + textbox(para(run("three")))))).toBe("one\ntwo\n\nthree");
  });

  it("reads a text box that comes after the paragraph text", () => {
    expect(text(para(run("body") + textbox(para(run("box")))))).toBe("body\nbox");
  });

  it("handles text boxes nested inside text boxes", () => {
    expect(text(para(run("a ") + textbox(para(run("b ") + textbox(para(run("c"))) + run(" d"))) + run(" e")))).toBe("a \nb \nc\n d\n e");
  });

  it("reads an empty self-closing paragraph next to a text box", () => {
    expect(text("<w:p/>" + para(textbox("<w:p/>" + para(run("box")))) + para(run("end")))).toBe("box\n\nend");
  });

  it("still drops deleted text inside a text box", () => {
    const deleted = "<w:del><w:r><w:t>gone</w:t></w:r></w:del>";
    expect(text(para(run("keep ") + textbox(para(run("box ") + deleted))))).toBe("keep \nbox ");
  });

  it("stops at a paragraph start tag that is cut off before its end", () => {
    expect(text(para(run("done")) + "<w:p attr=")).toBe("done");
    expect(text(para(run("done")) + "<w:p>never closed")).toBe("done");
  });

  it("stays linear with many unclosed nested paragraphs", () => {
    const start = performance.now();
    text(para(run("x")) + "<w:p>".repeat(200_000));
    expect(performance.now() - start).toBeLessThan(2000);
  });
});

describe("markup compatibility alternatives", () => {
  it("reads mc:Choice and not the mc:Fallback copy of the same content", () => {
    const alt =
      "<w:r><mc:AlternateContent><mc:Choice Requires=\"wps\">" +
      "<w:drawing><w:txbxContent>" + para(run("Box text")) + "</w:txbxContent></w:drawing></mc:Choice>" +
      "<mc:Fallback><w:pict><w:txbxContent>" + para(run("Box text")) + "</w:txbxContent></w:pict></mc:Fallback>" +
      "</mc:AlternateContent></w:r>";
    expect(text(para(run("Before box ") + alt + run(" after box")))).toBe("Before box \nBox text\n after box");
  });

  it("reads mc:Fallback when there is no mc:Choice", () => {
    const alt = "<mc:AlternateContent><mc:Fallback>" + run("only fallback") + "</mc:Fallback></mc:AlternateContent>";
    expect(text(para(alt))).toBe("only fallback");
  });
});

describe("outerBlocks", () => {
  it("ignores a start tag cut off before its closing bracket, even inside an open element", async () => {
    const { outerBlocks } = await import("../src/wordml.js");
    expect(outerBlocks("<w:p>a</w:p><w:p>b<w:p attr=", "w:p")).toEqual(["<w:p>a</w:p>"]);
    expect(outerBlocks("<a><b></b>", "b")).toEqual(["<b></b>"]);
    expect(outerBlocks("</b><b/>", "b")).toEqual(["<b/>"]);
  });

  it("stops at the first cut-off start tag and keeps what was found before it", async () => {
    const { outerBlocks } = await import("../src/wordml.js");
    expect(outerBlocks('<w:p>a</w:p><w:p a="<w:p a="<w:p a="', "w:p")).toEqual(["<w:p>a</w:p>"]);
    expect(outerBlocks("<w:p><w:p x", "w:p")).toEqual([]);
  });
});

describe("markup compatibility alternatives in slides and sheets", () => {
  it("reads a slide shape once when it is written as both choice and fallback", () => {
    const alt =
      '<mc:AlternateContent><mc:Choice Requires="x"><a:r><a:t>shape</a:t></a:r></mc:Choice>' +
      "<mc:Fallback><a:r><a:t>shape</a:t></a:r></mc:Fallback></mc:AlternateContent>";
    const zip = buildZip([{ name: "ppt/slides/slide1.xml", content: "<p:sld><a:p>" + alt + "</a:p></p:sld>" }]);
    expect(extractOoxmlText(zip, "pptx")).toBe("shape");
  });

  it("reads a worksheet cell once when it is written as both choice and fallback", () => {
    const cell = '<c t="inlineStr"><is><t>v</t></is></c>';
    const alt = '<mc:AlternateContent><mc:Choice Requires="x">' + cell + "</mc:Choice><mc:Fallback>" + cell + "</mc:Fallback></mc:AlternateContent>";
    const zip = buildZip([{ name: "xl/worksheets/sheet1.xml", content: "<row>" + alt + "</row>" }]);
    expect(extractOoxmlText(zip, "xlsx")).toBe("v");
  });
});
