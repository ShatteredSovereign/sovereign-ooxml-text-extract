/** Integration tests against small files written by real Office libraries (see test/fixtures/generate.py). */
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { extractOoxml, type OoxmlFormat } from "../src/index.js";

/** Read a fixture file from `test/fixtures`. */
function fixture(format: OoxmlFormat): Buffer {
  return readFileSync(fileURLToPath(new URL(`./fixtures/sample.${format}`, import.meta.url)));
}

describe("real Office files", () => {
  it("reads a docx: runs split mid-word are rejoined, entities decoded, table cells kept", () => {
    const result = extractOoxml(fixture("docx"), "docx");
    expect(result.text).toBe(
      "Quarterly summary\nRevenue grew 4 & 5 < 6, caf\u00e9.\nItem\nAmount\nHosting\n120",
    );
    expect(result.skippedEntries).toEqual([]);
  });

  it("reads an xlsx: rows, tab-separated cells, shared strings, and numeric sheet order", () => {
    const lines = extractOoxml(fixture("xlsx"), "xlsx").text.split("\n");
    expect(lines.slice(0, 2)).toEqual(["Item\tAmount\tNote", "Hosting\t120.5\tpaid & settled\t"]);
    expect(lines.slice(2)).toEqual(
      Array.from({ length: 10 }, (_, i) => `sheet-${String(i + 2)}`),
    );
  });

  it("reads a pptx: slides in order, each followed by its notes", () => {
    expect(extractOoxml(fixture("pptx"), "pptx").text).toBe(
      "First slide\nBody line one\nBody line two\nfirst note\nSecond slide\nBody line one\nBody line two\nsecond note",
    );
  });
});
