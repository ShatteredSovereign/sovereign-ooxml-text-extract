/** A spreadsheet's shared strings can be reused by any number of cells: the text must stay bounded. */
import { describe, expect, it } from "vitest";
import { extractOoxml } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';

/** A workbook whose shared strings hold one string of `length` characters, referenced by `cells` cells. */
function workbook(length: number, cells: number): Buffer {
  const strings = `<sst ${NS}><si><t>${"x".repeat(length)}</t></si></sst>`;
  const row = (n: number): string => `<row r="${String(n)}"><c r="A${String(n)}" t="s"><v>0</v></c></row>`;
  const sheet = `<worksheet ${NS}><sheetData>${Array.from({ length: cells }, (_, i) => row(i + 1)).join("")}</sheetData></worksheet>`;
  return buildZip([
    { name: "xl/sharedStrings.xml", content: strings },
    { name: "xl/worksheets/sheet1.xml", content: sheet },
  ]);
}

describe("shared strings reused by many cells", () => {
  it("does not throw when the text would be longer than a string can be (a 1 MiB string in 1,000 cells)", () => {
    const result = extractOoxml(workbook(1_048_576, 1000), "xlsx");
    expect(result.text).toBe("");
    expect(result.skippedEntries).toEqual([{ name: "xl/worksheets/sheet1.xml", reason: "size-limit" }]);
  });

  it("skips a sheet whose text would pass four times the XML budget, and reads one that stays under it", () => {
    const over = extractOoxml(workbook(50_000, 20), "xlsx", { maxXmlBytes: 200_000 });
    expect(over.skippedEntries.map((s) => s.reason)).toEqual(["size-limit"]);
    const under = extractOoxml(workbook(50_000, 10), "xlsx", { maxXmlBytes: 200_000 });
    expect(under.skippedEntries).toEqual([]);
    expect(under.text.split("\n")).toHaveLength(10);
  });

  it("keeps reading the other sheets after skipping one", () => {
    const big = workbook(50_000, 20);
    expect(extractOoxml(big, "xlsx", { maxXmlBytes: 200_000 }).text).toBe("");
    const strings = `<sst ${NS}><si><t>${"x".repeat(50_000)}</t></si><si><t>fine</t></si></sst>`;
    const sheet = (cell: string, n: number): string =>
      `<worksheet ${NS}><sheetData>${Array.from({ length: n }, (_, i) => `<row r="${String(i + 1)}"><c r="A${String(i + 1)}" t="s"><v>${cell}</v></c></row>`).join("")}</sheetData></worksheet>`;
    const zip = buildZip([
      { name: "xl/sharedStrings.xml", content: strings },
      { name: "xl/worksheets/sheet1.xml", content: sheet("0", 20) },
      { name: "xl/worksheets/sheet2.xml", content: sheet("1", 2) },
    ]);
    const result = extractOoxml(zip, "xlsx", { maxXmlBytes: 200_000 });
    expect(result.text).toBe("fine\nfine");
    expect(result.skippedEntries).toEqual([{ name: "xl/worksheets/sheet1.xml", reason: "size-limit" }]);
  });

  it("stops inside a single row of many cells", () => {
    const strings = `<sst ${NS}><si><t>${"y".repeat(60_000)}</t></si></sst>`;
    const cells = Array.from({ length: 30 }, (_, i) => `<c r="${String.fromCharCode(65 + i)}1" t="s"><v>0</v></c>`).join("");
    const sheet = `<worksheet ${NS}><sheetData><row r="1">${cells}</row></sheetData></worksheet>`;
    const zip = buildZip([
      { name: "xl/sharedStrings.xml", content: strings },
      { name: "xl/worksheets/sheet1.xml", content: sheet },
    ]);
    expect(extractOoxml(zip, "xlsx", { maxXmlBytes: 200_000 }).skippedEntries.map((s) => s.reason)).toEqual(["size-limit"]);
  });
});
