/**
 * Tests for attribute reading and tag matching: quoting styles, look-alike text
 * inside values, break tags that carry attributes, and linear-time matching.
 */
import { describe, expect, it } from "vitest";
import { extractOoxmlText } from "../src/index.js";
import { attribute } from "../src/xml.js";
import { buildZip } from "./helpers/zip.js";

/** Milliseconds `fn` takes to run once. */
function timed(fn: () => unknown): number {
  const start = performance.now();
  fn();
  return performance.now() - start;
}

describe("attribute", () => {
  it("reads double-quoted, single-quoted and bare values", () => {
    expect(attribute(' r="A1" t="s"', "t")).toBe("s");
    expect(attribute(" r='A1' t='s'", "t")).toBe("s");
    expect(attribute(" r=A1 t=s", "t")).toBe("s");
  });

  it("allows whitespace around the equals sign and any whitespace between attributes", () => {
    expect(attribute(' r = "A1"\n\tt\t=\t"s"', "t")).toBe("s");
  });

  it("stops a bare value at a slash, so a self-closing tag keeps its value", () => {
    expect(attribute(" t=s/", "t")).toBe("s");
  });

  it("returns an empty string for an empty value and undefined for a missing attribute", () => {
    expect(attribute(' t=""', "t")).toBe("");
    expect(attribute(' r="A1"', "t")).toBeUndefined();
    expect(attribute("", "t")).toBeUndefined();
  });

  it("does not match a prefixed name or a name that only ends the same way", () => {
    expect(attribute(' x:t="s" at="z"', "t")).toBeUndefined();
    expect(attribute(' x:t="s" t="n"', "t")).toBe("n");
  });

  it("is not fooled by attribute-looking text inside another value", () => {
    expect(attribute(` s=' t="s"' t="n"`, "t")).toBe("n");
    expect(attribute(` s=' t="s"'`, "t")).toBeUndefined();
    expect(attribute(` s=" t='s'"`, "t")).toBeUndefined();
  });

  it("reads the first of repeated attributes", () => {
    expect(attribute(' t="a" t="b"', "t")).toBe("a");
  });

  it("matches in linear time on attribute text built to defeat backtracking", () => {
    const n = 300_000;
    const shapes = [" ".repeat(n), " t".repeat(n), ` t=${"=".repeat(n)}`, " a=b".repeat(n) + " t=x", ` t="${"x".repeat(n)}`];
    for (const shape of shapes) expect(timed(() => attribute(shape, "t"))).toBeLessThan(1000);
  });
});

describe("xlsx cell types in other quoting styles", () => {
  const shared = { name: "xl/sharedStrings.xml", content: "<sst><si><t>SHARED</t></si></sst>" };
  const read = (sheet: string): string =>
    extractOoxmlText(buildZip([shared, { name: "xl/worksheets/sheet1.xml", content: sheet }]), "xlsx");

  it("resolves a shared string when t is single-quoted or bare", () => {
    expect(read("<row><c t='s'><v>0</v></c></row>")).toBe("SHARED");
    expect(read("<row><c t=s><v>0</v></c></row>")).toBe("SHARED");
    expect(read('<row><c t = "s"><v>0</v></c></row>')).toBe("SHARED");
  });

  it("reads an inline string when t is single-quoted", () => {
    expect(read("<row><c t='inlineStr'><is><t>inline</t></is></c></row>")).toBe("inline");
  });

  it("ignores a prefixed t and a t hidden inside another attribute's value", () => {
    expect(read('<row><c x:t="s"><v>0</v></c></row>')).toBe("0");
    expect(read(`<row><c s=' t="s"'><v>0</v></c></row>`)).toBe("0");
  });
});

describe("break tags that carry attributes", () => {
  const docx = (body: string): string =>
    extractOoxmlText(buildZip([{ name: "word/document.xml", content: `<w:body>${body}</w:body>` }]), "docx");
  const pptx = (body: string): string =>
    extractOoxmlText(buildZip([{ name: "ppt/slides/slide1.xml", content: `<p:sld>${body}</p:sld>` }]), "pptx");

  it("turns a Word page break or column break into a line break", () => {
    expect(docx('<w:p><w:r><w:t>one</w:t><w:br w:type="page"/><w:t>two</w:t></w:r></w:p>')).toBe("one\ntwo");
    expect(docx("<w:p><w:r><w:t>one</w:t><w:br w:type='column' /><w:t>two</w:t></w:r></w:p>")).toBe("one\ntwo");
  });

  it("does not treat a tab stop definition as a tab character", () => {
    const body = '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:t>a</w:t></w:r></w:p>';
    expect(docx(body)).toBe("a");
  });

  it("turns a slide line break that has properties into a line break", () => {
    expect(pptx('<a:p><a:r><a:t>one</a:t></a:r><a:br lang="en-US"><a:rPr/></a:br><a:r><a:t>two</a:t></a:r></a:p>')).toBe("one\ntwo");
  });

  it("matches break tags in linear time when they never end", () => {
    const n = 200_000;
    const hostile = `<w:p>${"<w:br ".repeat(n)}</w:p>${"<w:br x".repeat(n)}`;
    expect(timed(() => docx(hostile))).toBeLessThan(2000);
  });
});
