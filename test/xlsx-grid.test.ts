/**
 * Tests for worksheet grid layout: empty cells, merged ranges and skipped rows keep
 * their place, references that cannot be trusted fall back to reading order, and
 * padding cannot be used to multiply the output.
 */
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

/** A cell holding an inline string, with an optional reference. */
function cell(text: string, ref?: string): string {
  return `<c${ref === undefined ? "" : ` r="${ref}"`} t="inlineStr"><is><t>${text}</t></is></c>`;
}

/** The text of a worksheet whose XML is `sheetData`. */
function sheet(sheetData: string): string {
  return extractOoxmlText(buildZip([{ name: "xl/worksheets/sheet1.xml", content: sheetData }]), "xlsx");
}

describe("cell columns", () => {
  it("keeps empty columns between cells that skip them", () => {
    expect(sheet(`<row r="1">${cell("left", "A1")}${cell("right", "C1")}</row>`)).toBe("left\t\tright");
  });

  it("keeps empty columns before the first cell", () => {
    expect(sheet(`<row r="1">${cell("x", "C1")}</row>`)).toBe("\t\tx");
  });

  it("keeps the columns a merged range covers, since only its first cell is stored", () => {
    expect(sheet(`<row r="5">${cell("merged", "A5")}${cell("after", "D5")}</row>`)).toBe("merged\t\t\tafter");
  });

  it("places a cell without a reference right after the previous cell", () => {
    expect(sheet(`<row>${cell("a")}${cell("b")}${cell("c", "E1")}${cell("d")}</row>`)).toBe("a\tb\t\t\tc\td");
  });

  it("accepts lowercase references and any row digits", () => {
    expect(sheet(`<row>${cell("a", "a9")}${cell("b", "c10")}</row>`)).toBe("a\t\tb");
  });

  it("reads columns past Z", () => {
    expect(sheet(`<row>${cell("a", "A1")}${cell("b", "AB1")}</row>`)).toBe(`a${"\t".repeat(27)}b`);
  });

  it("places a repeated or out-of-order reference after the previous cell", () => {
    expect(sheet(`<row>${cell("a", "C1")}${cell("b", "A1")}${cell("c", "C1")}</row>`)).toBe("\t\ta\tb\tc");
  });

  it("falls back to reading order for references that are not cell references", () => {
    const refs = ["1A", "AAAA1", "XFE1", "$A$1", "", "A1B"];
    for (const ref of refs) expect(sheet(`<row>${cell("a")}${cell("b", ref)}</row>`)).toBe("a\tb");
  });

  it("reads the last real column and rejects the first invalid one", () => {
    expect(sheet(`<row>${cell("a", "XFD1")}</row>`)).toBe("\t".repeat(16_383) + "a");
  });
});

describe("rows", () => {
  const row = (n: number | null, text: string): string => `<row${n === null ? "" : ` r="${String(n)}"`}>${cell(text)}</row>`;

  it("shows missing rows between written rows as one blank line", () => {
    expect(sheet(row(1, "a") + row(3, "b"))).toBe("a\n\nb");
    expect(sheet(row(1, "a") + row(1000, "b"))).toBe("a\n\nb");
  });

  it("adds no blank line for consecutive rows or for rows before the first one", () => {
    expect(sheet(row(1, "a") + row(2, "b"))).toBe("a\nb");
    expect(sheet(row(7, "a") + row(8, "b"))).toBe("a\nb");
  });

  it("counts a self-closing row, and a row without a number, as the next row", () => {
    expect(sheet(`<row r="1"/>${row(2, "a")}`)).toBe("a");
    expect(sheet(row(1, "a") + row(null, "b") + row(4, "c"))).toBe("a\nb\n\nc");
  });

  it("ignores repeated, descending and non-numeric row numbers", () => {
    expect(sheet(row(5, "a") + row(5, "b") + row(2, "c") + row(3, "d"))).toBe("a\nb\nc\nd");
    expect(sheet('<row r="x">' + cell("a") + "</row>" + '<row r="-4">' + cell("b") + "</row>")).toBe("a\nb");
  });

  it("starts counting at a row without a number that comes first", () => {
    expect(sheet(row(null, "a") + row(9, "b"))).toBe("a\nb");
  });
});

describe("padding cap", () => {
  it("does not let hostile far-right references multiply the output", () => {
    const rows = 100_000;
    const xml = "<row>" + cell("x", "A1") + cell("y", "XFD1") + "</row>";
    const part = xml.repeat(rows);
    const text = sheet(part);
    // Each row would need 16,382 tabs for full fidelity: 1.6 billion characters in all.
    expect(text.length).toBeLessThan(part.length * 2 + 16_384);
    expect(text.split("\n")).toHaveLength(rows);
    expect(text.startsWith("x\t")).toBe(true);
  });

  it("keeps full alignment for a normal sparse sheet", () => {
    const xml = `<worksheet>${"<sheetViews>".repeat(50)}<sheetData><row>${cell("a", "A1")}${cell("z", "Z1")}</row></sheetData></worksheet>`;
    expect(sheet(xml)).toBe(`a${"\t".repeat(25)}z`);
  });
});

describe("real file: sparse.xlsx written by openpyxl", () => {
  it("keeps empty columns, the skipped row and the merged range", () => {
    const bytes = readFileSync(fileURLToPath(new URL("./fixtures/sparse.xlsx", import.meta.url)));
    expect(extractOoxmlText(bytes, "xlsx")).toBe("left\t\tright\n\nrow3\n\nmerged\t\t\tafter-merge");
  });
});
