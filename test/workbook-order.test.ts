/** Tests for worksheet order taken from xl/workbook.xml and xl/_rels/workbook.xml.rels. */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { resolveWorkbookTarget } from "../src/workbook.js";
import { buildZip } from "./helpers/zip.js";
import type { TestEntry } from "./helpers/zip.js";

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const RELS_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const WORKSHEET_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";

const cell = (text: string): string => '<worksheet><row><c t="inlineStr"><is><t>' + text + "</t></is></c></row></worksheet>";

function sheet(name: string, text?: string): TestEntry {
  return { name, content: cell(text ?? name) };
}

function workbook(sheets: string): string {
  return "<workbook " + R + "><sheets>" + sheets + "</sheets></workbook>";
}

function entry(id: string, target: string, attrs = ""): string {
  return '<Relationship Id="' + id + '" Type="' + WORKSHEET_TYPE + '" Target="' + target + '"' + attrs + "/>";
}

function rels(...items: string[]): string {
  return "<Relationships " + RELS_NS + ">" + items.join("") + "</Relationships>";
}

function book(entries: TestEntry[], wb?: string, rl?: string): Buffer {
  const all = [...entries];
  if (wb !== undefined) all.push({ name: "xl/workbook.xml", content: wb });
  if (rl !== undefined) all.push({ name: "xl/_rels/workbook.xml.rels", content: rl });
  return buildZip(all);
}

const THREE = [sheet("xl/worksheets/sheet1.xml", "ONE"), sheet("xl/worksheets/sheet2.xml", "TWO"), sheet("xl/worksheets/sheet3.xml", "THREE")];
const PAIR = rels(entry("rId1", "worksheets/sheet1.xml"), entry("rId2", "worksheets/sheet2.xml"));

describe("workbook sheet order", () => {
  it("reads sheets in the order workbook.xml lists them, not by part name", () => {
    const zip = book(
      THREE,
      workbook('<sheet name="C" sheetId="3" r:id="rId3"/><sheet name="A" sheetId="1" r:id="rId1"/><sheet name="B" sheetId="2" r:id="rId2"/>'),
      rels(entry("rId1", "worksheets/sheet1.xml"), entry("rId2", "worksheets/sheet2.xml"), entry("rId3", "worksheets/sheet3.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("THREE\nONE\nTWO");
  });

  it("resolves leading-slash, xl/-prefixed, dot-segment and percent-encoded targets", () => {
    const zip = book(
      THREE,
      workbook('<sheet r:id="a"/><sheet r:id="b"/><sheet r:id="c"/>'),
      rels(entry("a", "/xl/worksheets/sheet3.xml"), entry("b", "xl/worksheets/./sheet2.xml"), entry("c", "worksheets/sheet%31.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("THREE\nTWO\nONE");
  });

  it("resolves a target that walks up with .. inside the package", () => {
    const zip = book(
      THREE,
      workbook('<sheet r:id="a"/><sheet r:id="b"/>'),
      rels(entry("a", "../xl/worksheets/sheet2.xml"), entry("b", "worksheets/../worksheets/sheet1.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("TWO\nONE\nTHREE");
  });

  it("puts worksheets the workbook does not list after the listed ones, in part-name order", () => {
    const zip = book(
      [...THREE, sheet("xl/worksheets/sheet10.xml", "TEN")],
      workbook('<sheet r:id="rId3"/>'),
      rels(entry("rId3", "worksheets/sheet3.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("THREE\nONE\nTWO\nTEN");
  });

  it("keeps the shared-strings table readable when the order changes", () => {
    const zip = book(
      [
        { name: "xl/worksheets/sheet1.xml", content: '<row><c t="s"><v>0</v></c></row>' },
        { name: "xl/worksheets/sheet2.xml", content: '<row><c t="s"><v>1</v></c></row>' },
        { name: "xl/sharedStrings.xml", content: "<sst><si><t>Alpha</t></si><si><t>Beta</t></si></sst>" },
      ],
      workbook('<sheet r:id="rId2"/><sheet r:id="rId1"/>'),
      rels(entry("rId2", "worksheets/sheet2.xml"), entry("rId1", "worksheets/sheet1.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("Beta\nAlpha");
  });

  it("falls back to part-name order when the workbook or its relationships are missing", () => {
    const wb = workbook('<sheet r:id="rId3"/>');
    const rl = rels(entry("rId3", "worksheets/sheet3.xml"));
    expect(extractOoxmlText(book(THREE), "xlsx")).toBe("ONE\nTWO\nTHREE");
    expect(extractOoxmlText(book(THREE, wb), "xlsx")).toBe("ONE\nTWO\nTHREE");
    expect(extractOoxmlText(book(THREE, undefined, rl), "xlsx")).toBe("ONE\nTWO\nTHREE");
  });

  it("falls back when the workbook lists no resolvable sheet", () => {
    const zip = book(THREE, workbook('<sheet name="x"/>'), rels(entry("rId1", "worksheets/sheet1.xml")));
    expect(extractOoxmlText(zip, "xlsx")).toBe("ONE\nTWO\nTHREE");
    const unknown = book(THREE, workbook('<sheet r:id="nope"/>'), rels(entry("rId1", "worksheets/sheet1.xml")));
    expect(extractOoxmlText(unknown, "xlsx")).toBe("ONE\nTWO\nTHREE");
  });

  it("reads UTF-16 workbook and relationships parts", () => {
    const wb = workbook('<sheet r:id="rId2"/><sheet r:id="rId1"/>');
    const rl = PAIR;
    const zip = buildZip([
      ...THREE,
      { name: "xl/workbook.xml", content: Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(wb, "utf16le")]) },
      { name: "xl/_rels/workbook.xml.rels", content: Buffer.concat([Buffer.from([0xfe, 0xff]), Buffer.from(rl, "utf16le").swap16()]) },
    ]);
    expect(extractOoxmlText(zip, "xlsx")).toBe("TWO\nONE\nTHREE");
  });

  it("falls back when a metadata part is UTF-32, encrypted or over the metadata budget", () => {
    const wb = workbook('<sheet r:id="rId2"/><sheet r:id="rId1"/>');
    const utf32 = buildZip([...THREE, { name: "xl/workbook.xml", content: Buffer.concat([Buffer.from([0xff, 0xfe, 0, 0]), Buffer.from(wb)]) }, { name: "xl/_rels/workbook.xml.rels", content: PAIR }]);
    expect(extractOoxmlText(utf32, "xlsx")).toBe("ONE\nTWO\nTHREE");
    const encrypted = buildZip([...THREE, { name: "xl/workbook.xml", content: wb, flags: 1 }, { name: "xl/_rels/workbook.xml.rels", content: PAIR }]);
    expect(extractOoxmlText(encrypted, "xlsx")).toBe("ONE\nTWO\nTHREE");
    const big = buildZip([...THREE, { name: "xl/workbook.xml", content: wb + " ".repeat(4 * 1024 * 1024), method: 8 }, { name: "xl/_rels/workbook.xml.rels", content: PAIR }]);
    expect(extractOoxmlText(big, "xlsx")).toBe("ONE\nTWO\nTHREE");
  });

  it("does not charge the workbook and relationships against maxXmlBytes", () => {
    const zip = book([sheet("xl/worksheets/sheet1.xml", "ONE"), sheet("xl/worksheets/sheet2.xml", "TWO")], workbook('<sheet r:id="rId2"/><sheet r:id="rId1"/>'), PAIR);
    const budget = cell("ONE").length + cell("TWO").length;
    const result = extractOoxml(zip, "xlsx", { maxXmlBytes: budget });
    expect(result.text).toBe("TWO\nONE");
    expect(result.skippedEntries).toEqual([]);
  });

  it("ignores sheet entries inside comments", () => {
    const zip = book(THREE, "<workbook " + R + '><!-- <sheet r:id="rId1"/> --><sheets><sheet r:id="rId3"/><sheet r:id="rId2"/></sheets></workbook>', rels(entry("rId1", "worksheets/sheet1.xml"), entry("rId2", "worksheets/sheet2.xml"), entry("rId3", "worksheets/sheet3.xml")));
    expect(extractOoxmlText(zip, "xlsx")).toBe("THREE\nTWO\nONE");
  });

  it("reads prefixed sheet elements and a non-standard relationships prefix", () => {
    const wb = '<x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><x:sheets><x:sheet rel:id="rId2"/><x:sheet rel:id="rId1"/></x:sheets></x:workbook>';
    expect(extractOoxmlText(book(THREE, wb, PAIR), "xlsx")).toBe("TWO\nONE\nTHREE");
    const strict = '<workbook xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><sheets><sheet r:id="rId3"/></sheets></workbook>';
    expect(extractOoxmlText(book(THREE, strict, rels(entry("rId3", "worksheets/sheet3.xml"))), "xlsx")).toBe("THREE\nONE\nTWO");
  });

  it("reads a relationships prefix declared with single quotes", () => {
    const wb = "<workbook xmlns:q='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><sheets><sheet q:id='rId2'/><sheet q:id='rId1'/></sheets></workbook>";
    expect(extractOoxmlText(book(THREE, wb, PAIR), "xlsx")).toBe("TWO\nONE\nTHREE");
  });

  it("uses r:id when the relationships namespace is not declared, and decodes entities in ids", () => {
    const wb = '<workbook><sheets><sheet r:id="a&amp;b"/><sheet r:id="rId1"/></sheets></workbook>';
    const zip = book(THREE, wb, rels(entry("a&amp;b", "worksheets/sheet3.xml"), entry("rId1", "worksheets/sheet1.xml")));
    expect(extractOoxmlText(zip, "xlsx")).toBe("THREE\nONE\nTWO");
  });

  it("skips a sheet whose id uses an undeclared prefix while another prefix is bound", () => {
    const wb = workbook('<sheet rel:id="rId3"/><sheet r:id="rId2"/>');
    const zip = book(THREE, wb, rels(entry("rId2", "worksheets/sheet2.xml"), entry("rId3", "worksheets/sheet3.xml")));
    expect(extractOoxmlText(zip, "xlsx")).toBe("TWO\nONE\nTHREE");
  });

  it("ignores external relationships, whatever the case of TargetMode", () => {
    const zip = book(
      THREE,
      workbook('<sheet r:id="ext"/><sheet r:id="rId2"/><sheet r:id="rId1"/>'),
      rels(entry("ext", "worksheets/sheet3.xml", ' TargetMode="External"'), entry("rId2", "worksheets/sheet2.xml", ' TargetMode="internal"'), entry("rId1", "worksheets/sheet1.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("TWO\nONE\nTHREE");
  });

  it("ignores targets that climb out of the package", () => {
    const zip = book(
      THREE,
      workbook('<sheet r:id="up"/><sheet r:id="rId2"/>'),
      rels(entry("up", "../../xl/worksheets/sheet3.xml"), entry("rId2", "worksheets/sheet2.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("TWO\nONE\nTHREE");
    expect(resolveWorkbookTarget("/../sheet1.xml")).toBeNull();
    expect(resolveWorkbookTarget("/")).toBeNull();
    expect(resolveWorkbookTarget("worksheets\\sheet1.xml")).toBe("xl/worksheets/sheet1.xml");
    expect(resolveWorkbookTarget("worksheets/100%.xml")).toBe("xl/worksheets/100%.xml");
  });

  it("uses the first relationship when an id is repeated, and reads a sheet once when listed twice", () => {
    const zip = book(
      THREE,
      workbook('<sheet r:id="dup"/><sheet r:id="dup"/><sheet r:id="rId1"/><sheet r:id="same"/>'),
      rels(entry("dup", "worksheets/sheet3.xml"), entry("dup", "worksheets/sheet2.xml"), entry("rId1", "worksheets/sheet1.xml"), entry("same", "worksheets/sheet3.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("THREE\nONE\nTWO");
  });

  it("ignores relationships without an id or target, and sheet-like or relationship-like names", () => {
    const rl = "<Relationships " + RELS_NS + '><Relationship Target="worksheets/sheet3.xml"/><Relationship Id="noTarget"/><RelationshipX Id="rId2" Target="worksheets/sheet3.xml"/>' + entry("rId2", "worksheets/sheet2.xml") + "</Relationships>";
    const wb = workbook('<sheetPr r:id="rId3"/><sheet r:id="noTarget"/><sheet r:id="rId2"/>');
    expect(extractOoxmlText(book(THREE, wb, rl), "xlsx")).toBe("TWO\nONE\nTHREE");
  });

  it("ignores a listed target that is not a worksheet part, such as a chart sheet", () => {
    const zip = book(
      [...THREE, { name: "xl/chartsheets/sheet1.xml", content: cell("CHART") }],
      workbook('<sheet r:id="c"/><sheet r:id="rId2"/>'),
      rels(entry("c", "chartsheets/sheet1.xml"), entry("rId2", "worksheets/sheet2.xml")),
    );
    expect(extractOoxmlText(zip, "xlsx")).toBe("TWO\nONE\nTHREE");
  });

  it("keeps a duplicated worksheet part reported once and ordered by the workbook", () => {
    const zip = book(
      [...THREE, sheet("xl/worksheets/sheet3.xml", "COPY")],
      workbook('<sheet r:id="rId3"/><sheet r:id="rId1"/>'),
      rels(entry("rId3", "worksheets/sheet3.xml"), entry("rId1", "worksheets/sheet1.xml")),
    );
    const result = extractOoxml(zip, "xlsx");
    expect(result.text).toBe("THREE\nONE\nTWO");
    expect(result.skippedEntries).toEqual([{ name: "xl/worksheets/sheet3.xml", reason: "duplicate" }]);
  });

  it("does not change pptx ordering", () => {
    const zip = buildZip([
      { name: "ppt/slides/slide2.xml", content: "<a:p><a:r><a:t>two</a:t></a:r></a:p>" },
      { name: "ppt/slides/slide1.xml", content: "<a:p><a:r><a:t>one</a:t></a:r></a:p>" },
      { name: "xl/workbook.xml", content: workbook('<sheet r:id="x"/>') },
    ]);
    expect(extractOoxmlText(zip, "pptx")).toBe("one\ntwo");
  });
});
