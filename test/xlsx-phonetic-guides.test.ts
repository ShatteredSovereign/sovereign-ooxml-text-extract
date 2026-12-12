/** Tests for East Asian phonetic guides (ruby) stored beside the text they annotate. */
import { describe, expect, it } from "vitest";
import { extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

describe("phonetic guides", () => {
  it("does not append a shared string's phonetic guide to its text", () => {
    const zip = buildZip([
      { name: "xl/sharedStrings.xml", content: '<sst><si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/></si></sst>' },
      { name: "xl/worksheets/sheet1.xml", content: '<row><c t="s"><v>0</v></c></row>' },
    ]);
    expect(extractOoxmlText(zip, "xlsx")).toBe("東京");
  });

  it("does not append an inline string's phonetic guide to its text", () => {
    const sheet = '<row><c t="inlineStr"><is><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh></is></c><c t="inlineStr"><is><t>x</t></is></c></row>';
    expect(extractOoxmlText(buildZip([{ name: "xl/worksheets/sheet1.xml", content: sheet }]), "xlsx")).toBe("漢字\tx");
  });

  it("keeps rich-text runs joined after removing phonetic guides", () => {
    const sst = '<sst><si><r><t>東</t></r><r><t>京</t></r><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></si></sst>';
    const zip = buildZip([
      { name: "xl/sharedStrings.xml", content: sst },
      { name: "xl/worksheets/sheet1.xml", content: '<row><c t="s"><v>0</v></c></row>' },
    ]);
    expect(extractOoxmlText(zip, "xlsx")).toBe("東京");
  });

  it("handles many unclosed phonetic guides in linear time", () => {
    const sheet = '<row><c t="inlineStr"><is><t>a</t>' + "<rPh><t>b</t>".repeat(200_000) + "</is></c></row>";
    const start = performance.now();
    extractOoxmlText(buildZip([{ name: "xl/worksheets/sheet1.xml", content: sheet, method: 8 }]), "xlsx");
    expect(performance.now() - start).toBeLessThan(2000);
  });
});
