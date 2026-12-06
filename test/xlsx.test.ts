/** Tests for .xlsx extraction. */
import { describe, expect, it } from "vitest";
import { extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

const SHARED = "<sst><si><t>Alpha</t></si><si><r><t>Hello</t></r><r><t> world</t></r></si><si/></sst>";

/** Build an xlsx archive from a shared-strings table and worksheet XML. */
function xlsx(sheets: Record<string, string>, shared: string | null = SHARED): Buffer {
  const entries = Object.entries(sheets).map(([name, content]) => ({
    name: `xl/worksheets/${name}.xml`,
    content,
  }));
  if (shared !== null) entries.push({ name: "xl/sharedStrings.xml", content: shared });
  return buildZip(entries);
}

describe("xlsx", () => {
  it("reads shared strings, and joins rich-text runs", () => {
    const sheet = '<worksheet><sheetData><row><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row></sheetData></worksheet>';
    expect(extractOoxmlText(xlsx({ sheet1: sheet }), "xlsx")).toBe("Alpha\tHello world");
  });

  it("reads a shared string even when the table comes after the sheet in the archive", () => {
    const sheet = '<worksheet><c t="s"><v>0</v></c></worksheet>';
    expect(extractOoxmlText(xlsx({ sheet1: sheet }), "xlsx")).toBe("Alpha");
  });

  it("writes one line per row and tab-separates cells", () => {
    const sheet =
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2.5</v></c></row><row r="2"><c r="A2" t="s"><v>0</v></c></row>';
    expect(extractOoxmlText(xlsx({ sheet1: sheet }), "xlsx")).toBe("1\t2.5\nAlpha");
  });

  it("reads inline strings, formula strings and empty cells", () => {
    const sheet =
      '<row><c t="inlineStr"><is><t>Inline</t></is></c><c t="str"><f>A1&amp;B1</f><v>ab &amp; c</v></c><c/><c r="D1"></c></row>';
    expect(extractOoxmlText(xlsx({ sheet1: sheet }, null), "xlsx")).toBe("Inline\tab & c\t\t");
  });

  it("returns an empty string for a shared-string index that does not exist", () => {
    const sheet = '<row><c t="s"><v>99</v></c><c t="s"><v>2</v></c></row>';
    expect(extractOoxmlText(xlsx({ sheet1: sheet }), "xlsx")).toBe("\t");
  });

  it("reads worksheets in numeric order, not name order", () => {
    const sheet = (text: string): string => `<row><c t="inlineStr"><is><t>${text}</t></is></c></row>`;
    const zip = xlsx({ sheet10: sheet("TEN"), sheet2: sheet("TWO") }, null);
    expect(extractOoxmlText(zip, "xlsx")).toBe("TWO\nTEN");
  });

  it("ignores cells whose type needs a table that is missing", () => {
    const sheet = '<row><c t="s"><v>0</v></c></row>';
    expect(extractOoxmlText(xlsx({ sheet1: sheet }, null), "xlsx")).toBe("");
  });

  it("ignores non-sheet parts such as the workbook part", () => {
    const zip = buildZip([
      { name: "xl/workbook.xml", content: '<row><c t="inlineStr"><is><t>no</t></is></c></row>' },
      { name: "xl/worksheets/sheet1.xml", content: '<row><c t="inlineStr"><is><t>yes</t></is></c></row>' },
    ]);
    expect(extractOoxmlText(zip, "xlsx")).toBe("yes");
  });

  it("breaks ties between equal sheet numbers by name, so output order is deterministic", () => {
    const sheet = (text: string): string => `<row><c t="inlineStr"><is><t>${text}</t></is></c></row>`;
    const zip = xlsx({ sheet1: sheet("B"), sheet01: sheet("A") }, null);
    expect(extractOoxmlText(zip, "xlsx")).toBe("A\nB");
  });
});
