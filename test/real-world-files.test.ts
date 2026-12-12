/** Things found by running the library on real files from other writers: ruby text, escapes, part names, prefixes. */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

const docx = (xml: string): Buffer => buildZip([{ name: "word/document.xml", content: xml }]);
const xlsx = (parts: Record<string, string>): Buffer =>
  buildZip(Object.entries(parts).map(([name, content]) => ({ name, content })));

describe("ruby text in Word", () => {
  const ruby = (base: string, guide: string): string =>
    `<w:ruby><w:rubyPr><w:rubyAlign w:val="distributeSpace"/></w:rubyPr><w:rt><w:r><w:t>${guide}</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>${base}</w:t></w:r></w:rubyBase></w:ruby>`;

  it("reads the base text and leaves out the pronunciation guide", () => {
    const xml = `<w:p><w:r><w:t>前</w:t></w:r>${ruby("東京", "とうきょう")}<w:r><w:t>後</w:t></w:r></w:p>`;
    expect(extractOoxmlText(docx(xml), "docx")).toBe("前東京後");
  });

  it("does not mistake the right-to-left mark w:rtl for ruby text", () => {
    const xml = '<w:p><w:pPr><w:rPr><w:rtl/></w:rPr></w:pPr><w:r><w:t>keep</w:t></w:r></w:p>';
    expect(extractOoxmlText(docx(xml), "docx")).toBe("keep");
  });
});

describe("_xHHHH_ escapes in spreadsheet strings", () => {
  const sheet = (cells: string): string => `<worksheet xmlns="${S}"><sheetData><row>${cells}</row></sheetData></worksheet>`;

  it("decodes them in shared strings, inline strings and formula string results", () => {
    const parts = {
      "xl/sharedStrings.xml": `<sst xmlns="${S}"><si><t>a_x000D_b</t></si><si><t>lower_x000d_case</t></si></sst>`,
      "xl/worksheets/sheet1.xml": sheet(
        '<c t="s"><v>0</v></c><c t="s"><v>1</v></c><c t="inlineStr"><is><t>i_x0009_n</t></is></c><c t="str"><f>A1</f><v>f_x000A_v</v></c>',
      ),
    };
    expect(extractOoxmlText(xlsx(parts), "xlsx")).toBe("a\rb\tlower\rcase\ti\tn\tf\nv");
  });

  it("reads _x005F_ as an underscore, so an escaped escape stays text, and leaves bad escapes alone", () => {
    const parts = {
      "xl/sharedStrings.xml": `<sst xmlns="${S}"><si><t>_x005F_x000D_</t></si><si><t>_x00G0_ _x000_ x000D_</t></si></sst>`,
      "xl/worksheets/sheet1.xml": sheet('<c t="s"><v>0</v></c><c t="s"><v>1</v></c>'),
    };
    expect(extractOoxmlText(xlsx(parts), "xlsx")).toBe("_x000D_\t_x00G0_ _x000_ x000D_");
  });

  it("leaves numbers and other cell types untouched", () => {
    expect(extractOoxmlText(xlsx({ "xl/worksheets/sheet1.xml": sheet('<c><v>1_x0030_</v></c><c t="e"><v>#N/A_x0021_</v></c>') }), "xlsx")).toBe("1_x0030_\t#N/A_x0021_");
  });
});

describe("worksheet part names", () => {
  const sheet = (text: string): string => `<worksheet xmlns="${S}"><sheetData><row><c t="inlineStr"><is><t>${text}</t></is></c></row></sheetData></worksheet>`;

  it("reads worksheets that are not called sheetN.xml, in the order of the number that ends the name", () => {
    const zip = xlsx({
      "xl/worksheets/data2.xml": sheet("two"),
      "xl/worksheets/Sheet10.xml": sheet("ten"),
      "xl/worksheets/sheet.xml": sheet("zero"),
      "xl/worksheets/Sheet1.xml": sheet("one"),
    });
    expect(extractOoxmlText(zip, "xlsx")).toBe("zero\none\ntwo\nten");
  });

  it("ignores relationship parts, subfolders, other extensions and empty names", () => {
    const zip = xlsx({
      "xl/worksheets/_rels/sheet1.xml.rels": sheet("rels"),
      "xl/worksheets/sub/sheet1.xml": sheet("sub"),
      "xl/worksheets/sheet1.xml.bak": sheet("bak"),
      "xl/worksheets/.xml": sheet("empty"),
      "xl/worksheets/sheet1.xml": sheet("real"),
    });
    expect(extractOoxmlText(zip, "xlsx")).toBe("real");
  });

  it("classifies a 60,000-character part name without backtracking", () => {
    const started = performance.now();
    const zip = xlsx({ ["xl/worksheets/" + "1".repeat(60_000) + "x"]: sheet("no"), ["xl/worksheets/" + "1".repeat(60_000) + ".xml"]: sheet("yes") });
    expect(extractOoxmlText(zip, "xlsx")).toBe("yes");
    expect(performance.now() - started).toBeLessThan(1000);
  });
});

describe("namespace prefixes other than the usual ones", () => {
  it("reads a spreadsheet written with an x: prefix (shared strings, inline strings, values)", () => {
    const parts = {
      "xl/sharedStrings.xml": `<?xml version="1.0"?><x:sst xmlns:x="${S}"><x:si><x:t>shared</x:t></x:si></x:sst>`,
      "xl/worksheets/sheet1.xml": `<x:worksheet xmlns:x="${S}"><x:sheetData><x:row r="1"><x:c r="A1" t="s"><x:v>0</x:v></x:c><x:c r="B1" t="inlineStr"><x:is><x:r><x:t>in</x:t></x:r><x:r><x:t>line</x:t></x:r></x:is></x:c><x:c r="C1"><x:v>7</x:v></x:c></x:row></x:sheetData></x:worksheet>`,
    };
    expect(extractOoxmlText(xlsx(parts), "xlsx")).toBe("shared\tinline\t7");
  });

  it("reads Word text, tracked deletions included, written as ns0:", () => {
    const xml = `<ns0:document xmlns:ns0="${W}"><ns0:body><ns0:p><ns0:r><ns0:t>kept </ns0:t></ns0:r><ns0:del><ns0:r><ns0:delText>gone</ns0:delText></ns0:r></ns0:del><ns0:r><ns0:t>text</ns0:t></ns0:r></ns0:p></ns0:body></ns0:document>`;
    expect(extractOoxmlText(docx(xml), "docx")).toBe("kept text");
  });

  it("reads slide text written with another DrawingML prefix, and accepts single-quoted declarations", () => {
    const slide = `<p:sld xmlns:p='urn:p' xmlns:d="${A}"><d:p><d:r><d:t>hello</d:t></d:r></d:p></p:sld>`;
    expect(extractOoxmlText(buildZip([{ name: "ppt/slides/slide1.xml", content: slide }]), "pptx")).toBe("hello");
  });

  it("reads strict OOXML namespaces under a custom prefix", () => {
    const xml = '<q:document xmlns:q="http://purl.oclc.org/ooxml/wordprocessingml/main"><q:body><q:p><q:r><q:t>strict</q:t></q:r></q:p></q:body></q:document>';
    expect(extractOoxmlText(docx(xml), "docx")).toBe("strict");
  });

  it("leaves parts alone that already use the usual prefix or the default namespace", () => {
    const xml = `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>usual</w:t></w:r></w:p></w:body></w:document>`;
    expect(extractOoxmlText(docx(xml), "docx")).toBe("usual");
    const sheet = `<worksheet xmlns="${S}"><sheetData><row><c t="inlineStr"><is><t>default</t></is></c></row></sheetData></worksheet>`;
    expect(extractOoxmlText(xlsx({ "xl/worksheets/sheet1.xml": sheet }), "xlsx")).toBe("default");
  });

  it("does not rename when the usual prefix is already bound to something else in the part", () => {
    const xml = `<ns0:document xmlns:ns0="${W}" xmlns:w="urn:other"><ns0:body><ns0:p><ns0:r><ns0:t>x</ns0:t></ns0:r></ns0:p></ns0:body></ns0:document>`;
    expect(extractOoxml(docx(xml), "docx").text).toBe("");
  });

  it("ignores a declaration that is not on the root element, and parts with no element at all", () => {
    const nested = `<root><ns0:body xmlns:ns0="${W}"><ns0:p><ns0:r><ns0:t>x</ns0:t></ns0:r></ns0:p></ns0:body></root>`;
    expect(extractOoxml(docx(nested), "docx").text).toBe("");
    expect(extractOoxml(docx("just text, no markup"), "docx").text).toBe("");
  });

  it("reads a root tag that carries other namespaces too", () => {
    const xml = `<ns0:document xmlns:r="urn:r" xmlns:ns0="${W}" xmlns:mc="urn:mc"><ns0:p><ns0:r><ns0:t>many</ns0:t></ns0:r></ns0:p></ns0:document>`;
    expect(extractOoxmlText(docx(xml), "docx")).toBe("many");
  });
});
