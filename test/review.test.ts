/** Deterministic review flags, fidelity scoring, compatibility and bounds tests. */
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { extractOoxml, type OoxmlFormat } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

function fixture(name: string): Buffer {
  return readFileSync(fileURLToPath(new URL("./fixtures/" + name, import.meta.url)));
}

describe("backward compatibility", () => {
  const cases: readonly [string, OoxmlFormat][] = [
    ["sample.docx", "docx"],
    ["tracked.docx", "docx"],
    ["sample.xlsx", "xlsx"],
    ["sparse.xlsx", "xlsx"],
    ["sample.pptx", "pptx"],
  ];

  for (const [name, format] of cases) {
    it("keeps v0.2.0 output keys and values identical for " + name, () => {
      const bytes = fixture(name);
      const plain = extractOoxml(bytes, format);
      expect(Object.keys(plain).sort()).toEqual(["entryLimitReached", "skippedEntries", "text", "truncated"]);
      expect("review" in plain).toBe(false);

      const reviewed = extractOoxml(bytes, format, { review: true });
      expect(reviewed.text).toBe(plain.text);
      expect(reviewed.truncated).toBe(plain.truncated);
      expect(reviewed.entryLimitReached).toBe(plain.entryLimitReached);
      expect(reviewed.skippedEntries).toEqual(plain.skippedEntries);
      expect(reviewed.emptyReason).toBe(plain.emptyReason);
      expect(reviewed.review?.version).toBe(1);
    });
  }
});

describe("existing fixtures with review: true", () => {
  it("reports sample.docx as clean (table info flag only, thumbnails ignored)", () => {
    const rev = extractOoxml(fixture("sample.docx"), "docx", { review: true }).review!;
    expect(rev.tier).toBe("clean");
    expect(rev.fidelityScore).toBe(98);
    expect(rev.flags.map((f) => f.code)).toEqual(["table_structure_flattened"]);
    expect(rev.stats.mediaBytes).toBe(0);
  });

  it("reports sample.pptx as clean with score 100", () => {
    const rev = extractOoxml(fixture("sample.pptx"), "pptx", { review: true }).review!;
    expect(rev.tier).toBe("clean");
    expect(rev.fidelityScore).toBe(100);
    expect(rev.flags).toEqual([]);
  });

  it("reports sparse.xlsx merged_cells x1 info, score 98, clean", () => {
    const rev = extractOoxml(fixture("sparse.xlsx"), "xlsx", { review: true }).review!;
    expect(rev.tier).toBe("clean");
    expect(rev.fidelityScore).toBe(98);
    expect(rev.flags).toHaveLength(1);
    expect(rev.flags[0]).toMatchObject({
      code: "merged_cells",
      severity: "info",
      count: 1,
      location: { format: "xlsx", part: "xl/worksheets/sheet1.xml", sheet: "Sparse", range: "A5:C5" },
    });
  });

  it("reports sample.xlsx formula_no_cached_value x1 at Ledger!D2, score 88, review_recommended", () => {
    const rev = extractOoxml(fixture("sample.xlsx"), "xlsx", { review: true }).review!;
    expect(rev.tier).toBe("review_recommended");
    expect(rev.fidelityScore).toBe(88);
    expect(rev.flags).toHaveLength(1);
    expect(rev.flags[0]).toMatchObject({
      code: "formula_no_cached_value",
      severity: "warn",
      count: 1,
      location: { format: "xlsx", part: "xl/worksheets/sheet1.xml", sheet: "Ledger", cell: "D2" },
    });
  });

  it("reports tracked.docx tracked_insertions and tracked_deletions as info, clean", () => {
    const rev = extractOoxml(fixture("tracked.docx"), "docx", { review: true }).review!;
    expect(rev.tier).toBe("clean");
    expect(rev.fidelityScore).toBe(96);
    expect(rev.flags.map((f) => f.code)).toEqual(["tracked_deletions", "tracked_insertions"]);
  });
});

describe("package-level review flags", () => {
  it("reports clean documents with no media as score 100, clean, empty flags", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: "<w:p><w:r><w:t>Clean</w:t></w:r></w:p>" },
      { name: "docProps/thumbnail.jpeg", content: Buffer.alloc(1024, 1) },
    ]);
    const rev = extractOoxml(zip, "docx", { review: true }).review!;
    expect(rev.fidelityScore).toBe(100);
    expect(rev.tier).toBe("clean");
    expect(rev.flags).toEqual([]);
    expect(rev.omitted).toEqual({});
    expect(rev.scanIncomplete).toBe(false);
    expect(rev.stats.mediaBytes).toBe(0);
    expect(rev.stats.partsRead).toBe(1);
    expect(rev.stats.textChars).toBe(5);
  });

  it("flags unreadable inputs (non-buffer, random bytes, encrypted OLE, no text parts) as score <= 60, review_required", () => {
    const nonBuf = extractOoxml(null as unknown as Uint8Array, "docx", { review: true }).review!;
    expect(nonBuf.fidelityScore).toBe(60);
    expect(nonBuf.tier).toBe("review_required");
    expect(nonBuf.flags[0]?.code).toBe("input_unreadable");

    const rand = extractOoxml(Buffer.from("random non-zip bytes"), "xlsx", { review: true }).review!;
    expect(rand.fidelityScore).toBe(60);
    expect(rand.tier).toBe("review_required");

    const ole = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
    const enc = extractOoxml(ole, "pptx", { review: true }).review!;
    expect(enc.fidelityScore).toBe(60);
    expect(enc.tier).toBe("review_required");
    expect(enc.flags[0]?.summary).toContain("encrypted");

    const wrong = extractOoxml(buildZip([{ name: "other.txt", content: "hi" }]), "docx", { review: true }).review!;
    expect(wrong.fidelityScore).toBe(60);
    expect(wrong.tier).toBe("review_required");
    expect(wrong.flags[0]?.code).toBe("input_unreadable");
  });

  it("flags a central directory that stops at a bad header", () => {
    const zip = buildZip([
      { name: "word/other.xml", content: "x" },
      { name: "word/document.xml", content: "<w:p><w:r><w:t>kept?</w:t></w:r></w:p>" },
    ]);
    const first = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
    const second = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]), first + 1);
    zip.writeUInt32LE(0, second);
    const review = extractOoxml(zip, "docx", { review: true }).review!;
    expect(review.tier).toBe("review_required");
    expect(review.flags.map((flag) => flag.code)).toContain("directory_incomplete");
  });

  it("does not stay clean when a bad later header leaves the first text part readable", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: "<w:p><w:r><w:t>kept</w:t></w:r></w:p>" },
      { name: "word/header1.xml", content: "<w:p><w:r><w:t>lost</w:t></w:r></w:p>" },
    ]);
    const first = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]));
    const second = zip.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02]), first + 1);
    zip.writeUInt32LE(0, second);
    const result = extractOoxml(zip, "docx", { review: true });
    expect(result.text).toBe("kept");
    expect(result.directoryIncomplete).toBe(true);
    expect(result.review?.tier).toBe("review_required");
    expect(result.review?.flags.map((flag) => flag.code)).toContain("directory_incomplete");
  });

  it("flags output_truncated, entry_limit_reached, part_skipped and duplicate_part", () => {
    const truncated = extractOoxml(
      buildZip([{ name: "word/document.xml", content: "<w:p><w:r><w:t>Hello world</w:t></w:r></w:p>" }]),
      "docx",
      { maxOutputChars: 5, review: true },
    ).review!;
    expect(truncated.tier).toBe("review_required");
    expect(truncated.flags.map((f) => f.code)).toContain("output_truncated");

    const limited = extractOoxml(
      buildZip([
        { name: "ppt/slides/slide1.xml", content: "<a:p><a:r><a:t>1</a:t></a:r></a:p>" },
        { name: "ppt/slides/slide2.xml", content: "<a:p><a:r><a:t>2</a:t></a:r></a:p>" },
      ]),
      "pptx",
      { maxEntries: 1, review: true },
    ).review!;
    expect(limited.flags.map((f) => f.code)).toContain("entry_limit_reached");

    const skipped = extractOoxml(
      buildZip([
        { name: "word/document.xml", content: "<w:p><w:r><w:t>A</w:t></w:r></w:p>" },
        { name: "word/document.xml", content: "<w:p><w:r><w:t>B</w:t></w:r></w:p>" },
      ]),
      "docx",
      { review: true },
    ).review!;
    expect(skipped.flags.map((f) => f.code)).toContain("duplicate_part");

    const corrupt = extractOoxml(
      buildZip([
        { name: "ppt/slides/slide1.xml", content: "<a:p><a:r><a:t>ok</a:t></a:r></a:p>" },
        { name: "ppt/slides/slide2.xml", content: "bad", method: 8, rawData: Buffer.from([1, 2, 3]) },
      ]),
      "pptx",
      { review: true },
    ).review!;
    const skipFlag = corrupt.flags.find((f) => f.code === "part_skipped");
    expect(skipFlag?.severity).toBe("high");
    expect(skipFlag?.suggestedAction).toBe("human_review");

    const sizeLimited = extractOoxml(
      buildZip([{ name: "word/document.xml", content: "<w:p><w:r><w:t>" + "a".repeat(200) + "</w:t></w:r></w:p>" }]),
      "docx",
      { maxXmlBytes: 50, review: true },
    ).review!;
    expect(sizeLimited.flags.find((f) => f.code === "part_skipped")?.suggestedAction).toBe("increase_budget");
  });

  it("flags embedded_image (promoted to high with low_text_for_size) and embedded_object", () => {
    const pastedScan = buildZip([
      { name: "word/document.xml", content: "<w:p/>" },
      { name: "word/media/image1.png", content: Buffer.alloc(210 * 1024, 0x42) },
      { name: "word/embeddings/object1.bin", content: Buffer.from("ole") },
    ]);
    const rev = extractOoxml(pastedScan, "docx", { review: true }).review!;
    expect(rev.tier).toBe("review_required");
    expect(rev.stats.mediaBytes).toBe(210 * 1024);
    expect(rev.flags.find((f) => f.code === "embedded_image")?.severity).toBe("high");
    expect(rev.flags.find((f) => f.code === "low_text_for_size")?.severity).toBe("high");
    expect(rev.flags.find((f) => f.code === "embedded_object")?.severity).toBe("high");

    const normalImage = buildZip([
      { name: "word/document.xml", content: "<w:p><w:r><w:t>Plenty of text</w:t></w:r></w:p>" },
      { name: "word/media/logo.jpg", content: Buffer.alloc(100, 1) },
    ]);
    const normRev = extractOoxml(normalImage, "docx", { review: true }).review!;
    expect(normRev.tier).toBe("review_recommended");
    expect(normRev.flags.find((f) => f.code === "embedded_image")?.severity).toBe("warn");
  });

  it("flags review_scan_incomplete when maxReviewXmlBytes is exhausted", () => {
    const zip = buildZip([
      { name: "word/document.xml", content: "<w:p><w:r><w:t>Body</w:t></w:r></w:p>" },
      { name: "word/comments.xml", content: "<w:comments><w:comment><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>" },
    ]);
    const rev = extractOoxml(zip, "docx", { review: true, reviewLimits: { maxReviewXmlBytes: 10 } }).review!;
    expect(rev.scanIncomplete).toBe(true);
    expect(rev.tier).toBe("review_required");
    expect(rev.flags.map((f) => f.code)).toContain("review_scan_incomplete");

    const zeroBudget = extractOoxml(zip, "docx", { review: true, reviewLimits: { maxReviewXmlBytes: 0 } }).review!;
    expect(zeroBudget.scanIncomplete).toBe(true);
  });
});

describe("docx review detectors", () => {
  it("detects vanish, comments, footnotes, endnotes, headers/footers, altChunk, sdt, floating content, tables and unresolved w:del", () => {
    const docXml =
      "<w:body>" +
      '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Secret</w:t></w:r><w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Visible</w:t></w:r><w:r><w:rPr><w:vanish w:val="false"/></w:rPr><w:t>Visible2</w:t></w:r></w:p>' +
      '<w:p><w:drawing><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></w:drawing></w:p>' +
      "<w:p><w:drawing><a:blip/></w:drawing></w:p>" +
      "<w:p><w:del><w:del><w:r><w:t>Nested</w:t></w:r></w:del></w:del></w:p>" +
      "<w:altChunk r:id=\"rId1\"/>" +
      "<w:sdt><w:sdtContent><w:p><w:r><w:t>Ctrl</w:t></w:r></w:p></w:sdtContent></w:sdt>" +
      '<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Span</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
      "</w:body>";
    const zip = buildZip([
      { name: "word/document.xml", content: docXml },
      { name: "word/comments.xml", content: "<w:comments><w:comment w:id=\"0\"><w:p><w:r><w:t>Hi</w:t></w:r></w:p></w:comment></w:comments>" },
      { name: "word/comments.xml", content: "<w:comments/>" },
      {
        name: "word/footnotes.xml",
        content:
          '<w:footnotes><w:footnote w:type="separator"><w:p><w:r><w:t>-</w:t></w:r></w:p></w:footnote>' +
          "<w:footnote><w:p><w:r><w:t>Real footnote</w:t></w:r></w:p></w:footnote></w:footnotes>",
      },
      { name: "word/endnotes.xml", content: "<w:endnotes><w:endnote><w:p><w:r><w:t>Real endnote</w:t></w:r></w:p></w:endnote></w:endnotes>" },
      { name: "word/header1.xml", content: "<w:hdr><w:p><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>" },
      { name: "word/footer1.xml", content: "<w:ftr><w:p/></w:ftr>" },
    ]);
    const rev = extractOoxml(zip, "docx", { review: true }).review!;
    const codes = new Set(rev.flags.map((f) => f.code));
    expect(codes).toContain("hidden_text");
    expect(codes).toContain("floating_content");
    expect(codes).toContain("tracked_change_unresolved");
    expect(codes).toContain("alt_chunk");
    expect(codes).toContain("content_controls");
    expect(codes).toContain("table_structure_flattened");
    expect(codes).toContain("comments_present");
    expect(codes).toContain("footnotes_not_read");
    expect(codes).toContain("endnotes_not_read");
    expect(codes).toContain("headers_footers_not_read");
    expect(rev.flags.find((f) => f.code === "floating_content")?.severity).toBe("warn");
    expect(rev.flags.find((f) => f.code === "table_structure_flattened")?.severity).toBe("warn");
  });

  it("detects unclosed w:del, unterminated w:moveFrom, active vanish w:val=1, and empty_text_unread_parts", () => {
    const unclosed = buildZip([
      { name: "word/document.xml", content: "<w:p><w:del><w:r><w:t>Oops</w:t></w:r></w:p>" },
    ]);
    expect(extractOoxml(unclosed, "docx", { review: true }).review!.flags.map((f) => f.code)).toContain(
      "tracked_change_unresolved",
    );

    const unterminated = buildZip([
      { name: "word/document.xml", content: "<w:p><w:moveFrom attr" },
    ]);
    expect(extractOoxml(unterminated, "docx", { review: true }).review!.flags.map((f) => f.code)).toContain(
      "tracked_change_unresolved",
    );

    const vanishOne = buildZip([
      { name: "word/document.xml", content: '<w:p><w:r><w:rPr><w:vanish w:val="1"/></w:rPr><w:t>H</w:t></w:r></w:p>' },
    ]);
    expect(extractOoxml(vanishOne, "docx", { review: true }).review!.flags.map((f) => f.code)).toContain("hidden_text");

    const unreadOnly = buildZip([
      { name: "word/document.xml", content: "<w:p/>" },
      { name: "word/header1.xml", content: "<w:hdr><w:p><w:r><w:t>Only in header</w:t></w:r></w:p></w:hdr>" },
    ]);
    const rev = extractOoxml(unreadOnly, "docx", { review: true }).review!;
    expect(rev.flags.map((f) => f.code)).toContain("empty_text_unread_parts");
  });
});

describe("xlsx review detectors", () => {
  it("detects hidden + veryHidden sheets, hidden rows/cols, multi-cell merges, external links, charts, unread sheet kinds, comments and unlisted sheets", () => {
    const sheet1 =
      "<worksheet>" +
      '<cols><col min="3" max="4" hidden="1"/><col min="5" max="5" hidden="true"/><col min="27" max="27" hidden="1"/><col min="1" max="1" hidden="0"/></cols>' +
      "<sheetData>" +
      '<row r="2" hidden="1"><c r="A2"><v>1</v></c></row>' +
      '<row r="3" hidden="true"><c r="A3"><v>2</v></c></row>' +
      '<row hidden="1"><c r="A4"><v>3</v></c></row>' +
      '<row r="8" hidden="1"><c r="A8"><f>[1]Other!A1</f><v>42</v></c></row>' +
      "</sheetData>" +
      '<mergeCells><mergeCell ref="A1:B2"/><mergeCell ref=""/></mergeCells>' +
      "</worksheet>";
    const zip = buildZip([
      { name: "xl/worksheets/sheet1.xml", content: sheet1 },
      { name: "xl/worksheets/sheet2.xml", content: "<worksheet><sheetData/></worksheet>" },
      { name: "xl/worksheets/sheet3.xml", content: "<worksheet><sheetData/></worksheet>" },
      {
        name: "xl/workbook.xml",
        content:
          '<workbook><sheets><sheet name="Hid" state="hidden" r:id="rId1"/><sheet name="VHide" state="veryHidden" r:id="rId2"/></sheets></workbook>',
      },
      {
        name: "xl/_rels/workbook.xml.rels",
        content:
          '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>',
      },
      { name: "xl/externalLinks/externalLink1.xml", content: "<externalLink/>" },
      { name: "xl/charts/chart1.xml", content: "<chartSpace/>" },
      { name: "xl/chartsheets/sheet1.xml", content: "<chartsheet/>" },
      { name: "xl/comments1.xml", content: "<comments/>" },
    ]);
    const rev = extractOoxml(zip, "xlsx", { review: true }).review!;
    const byCode = (code: string): typeof rev.flags => rev.flags.filter((f) => f.code === code);
    expect(byCode("hidden_sheet")[0]?.location).toMatchObject({ sheet: "Hid" });
    expect(byCode("very_hidden_sheet")[0]?.location).toMatchObject({ sheet: "VHide" });
    expect(byCode("unlisted_sheet")[0]?.location).toMatchObject({ part: "xl/worksheets/sheet3.xml" });
    expect(byCode("hidden_rows")[0]?.samples).toMatchObject([{ rows: "2:4" }, { rows: "8" }]);
    expect(byCode("hidden_columns")[0]?.samples).toMatchObject([{ columns: "C:E" }, { columns: "AA" }]);
    expect(byCode("merged_cells")[0]?.severity).toBe("warn");
    expect(byCode("external_workbook_link").length).toBe(2);
    expect(byCode("chart_or_drawing")).toHaveLength(1);
    expect(byCode("unread_sheet_kind")).toHaveLength(1);
    expect(byCode("comments_present")).toHaveLength(1);
  });

  it("detects every Excel formula error literal as high / review_required", () => {
    const errors = ["#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "#GETTING_DATA", "#SPILL!", "#CALC!"];
    for (const err of errors) {
      const zip = buildZip([
        { name: "xl/worksheets/sheet1.xml", content: '<row r="1"><c r="A1" t="e"><v>' + err + "</v></c></row>" },
      ]);
      const rev = extractOoxml(zip, "xlsx", { review: true }).review!;
      expect(rev.tier).toBe("review_required");
      expect(rev.flags.find((f) => f.code === "formula_error_value")?.severity).toBe("high");
    }
  });

  it("collapses 5,000 formula cells without cached values into 1 flag with bounded JSON (< 10 KB)", () => {
    const rows = Array.from(
      { length: 5000 },
      (_, i) => '<row r="' + String(i + 2) + '"><c r="D' + String(i + 2) + '"><f>B2*2</f><v></v></c></row>',
    ).join("");
    const zip = buildZip([{ name: "xl/worksheets/sheet1.xml", content: "<sheetData>" + rows + "</sheetData>" }]);
    const rev = extractOoxml(zip, "xlsx", { review: true }).review!;
    expect(rev.flags).toHaveLength(1);
    expect(rev.flags[0]).toMatchObject({
      code: "formula_no_cached_value",
      count: 5000,
      location: { format: "xlsx", part: "xl/worksheets/sheet1.xml", range: "D2:D5001" },
    });
    expect(rev.flags[0]!.samples.length).toBeLessThanOrEqual(5);
    expect(JSON.stringify(rev).length).toBeLessThan(10_000);
  });

  it("collapses horizontal cell runs, handles missing cell refs, and detects sheet_text_padding_capped", () => {
    const horiz = buildZip([
      {
        name: "xl/worksheets/sheet1.xml",
        content:
          '<row r="1"><c r="A1"><f>1</f></c><c r="B1"><f>2</f></c><c r="C1"><f>3</f></c><c><f>4</f></c></row>',
      },
    ]);
    const hRev = extractOoxml(horiz, "xlsx", { review: true }).review!;
    expect(hRev.flags[0]?.samples[0]).toMatchObject({ range: "A1:C1" });
    expect(hRev.flags[0]?.count).toBe(4);

    // Exhaust MIN_PADDING (16,384) across 3 rows at column XFD.
    const wideRows = '<row r="1"><c r="XFD1"><v>1</v></c></row><row r="2"><c r="XFD2"><v>2</v></c></row>';
    const capped = extractOoxml(
      buildZip([{ name: "xl/worksheets/sheet1.xml", content: wideRows }]),
      "xlsx",
      { review: true },
    ).review!;
    expect(capped.flags.map((f) => f.code)).toContain("sheet_text_padding_capped");
  });
});

describe("pptx review detectors", () => {
  it("detects image-only slide (high), image+text slide (warn), charts, tables, OLE, hidden slides, comments and reordered sldIdLst", () => {
    const zip = buildZip([
      { name: "ppt/slides/slide1.xml", content: '<p:sld show="0"><p:cSld><p:spTree><p:pic/></p:spTree></p:cSld></p:sld>' },
      {
        name: "ppt/slides/slide2.xml",
        content:
          "<p:sld><p:cSld><p:spTree>" +
          "<p:pic/><a:p><a:r><a:t>Caption</a:t></a:r></a:p>" +
          '<p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphic></p:graphicFrame>' +
          "<a:tbl/><p:oleObj/>" +
          "</p:spTree></p:cSld></p:sld>",
      },
      { name: "ppt/comments/comment1.xml", content: "<p:cmLst/>" },
      {
        name: "ppt/presentation.xml",
        content: '<p:presentation><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId1"/></p:sldIdLst></p:presentation>',
      },
      {
        name: "ppt/_rels/presentation.xml.rels",
        content:
          '<Relationships><Relationship Id="rId1" Target="slides/slide1.xml"/><Relationship Id="rId2" Target="slides/slide2.xml"/></Relationships>',
      },
    ]);
    const rev = extractOoxml(zip, "pptx", { review: true }).review!;
    expect(rev.tier).toBe("review_required");
    const slide1Pic = rev.flags.find((f) => f.code === "slide_image" && f.location.format === "pptx" && f.location.slide === 1);
    const slide2Pic = rev.flags.find((f) => f.code === "slide_image" && f.location.format === "pptx" && f.location.slide === 2);
    expect(slide1Pic?.severity).toBe("high");
    expect(slide2Pic?.severity).toBe("warn");
    const codes = new Set(rev.flags.map((f) => f.code));
    expect(codes).toContain("hidden_slide");
    expect(codes).toContain("chart_or_diagram");
    expect(codes).toContain("table_on_slide");
    expect(codes).toContain("embedded_object");
    expect(codes).toContain("comments_present");
    expect(codes).toContain("slide_order_differs");
  });
});

describe("flag caps, omitted counts and custom reviewLimits", () => {
  it("caps 300 distinct flag scopes at maxFlags (100) and summarizes the rest in omitted", () => {
    const entries = Array.from({ length: 300 }, (_, i) => ({
      name: "ppt/slides/slide" + String(i + 1) + ".xml",
      content: "<p:sld><p:cSld><p:spTree><a:tbl/><a:p><a:r><a:t>T</a:t></a:r></a:p></p:spTree></p:cSld></p:sld>",
    }));
    const rev = extractOoxml(buildZip(entries), "pptx", { review: true }).review!;
    expect(rev.flags).toHaveLength(100);
    expect(rev.omitted).toEqual({ table_on_slide: 200 });
  });

  it("handles custom maxFlags, maxSamplesPerFlag and non-finite limits safely", () => {
    const zip = buildZip([
      { name: "xl/worksheets/sheet1.xml", content: '<row r="1"><c r="A1"><f>1</f></c><c r="C1"><f>2</f></c></row>' },
    ]);
    const zeroSamples = extractOoxml(zip, "xlsx", {
      review: true,
      reviewLimits: { maxSamplesPerFlag: 0, maxFlags: Number.NaN },
    }).review!;
    expect(zeroSamples.flags[0]?.samples).toEqual([]);
  });
});

describe("review edge cases and branch coverage", () => {
  it("handles corrupt or UTF-32 extra docx parts, vanish=0 only, empty notes, and self-closing drawings", () => {
    const utf32Bom = Buffer.from([0x00, 0x00, 0xfe, 0xff, 0, 0, 0, 0x3c]);
    const zip = buildZip([
      {
        name: "word/document.xml",
        content:
          '<w:p><w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Visible</w:t></w:r></w:p>' +
          "<w:p><w:drawing/></w:p>" +
          "<w:p><w:del/><w:r><w:t>SelfClosingDel</w:t></w:r></w:p>",
      },
      { name: "word/comments.xml", content: "bad", method: 8, rawData: Buffer.from([1, 2, 3]) },
      { name: "word/footnotes.xml", content: utf32Bom },
      { name: "word/endnotes.xml", content: '<w:endnotes><w:endnote w:type="continuationSeparator"><w:p><w:r><w:t>-</w:t></w:r></w:p></w:endnote></w:endnotes>' },
      { name: "word/header1.xml", content: "bad", method: 8, rawData: Buffer.from([1, 2, 3]) },
    ]);
    const rev = extractOoxml(zip, "docx", { review: true }).review!;
    expect(rev.scanIncomplete).toBe(false);
    expect(rev.flags.map((f) => f.code)).toContain("floating_content");
    expect(rev.flags.map((f) => f.code)).not.toContain("hidden_text");
    expect(rev.flags.map((f) => f.code)).not.toContain("comments_present");
    expect(rev.flags.map((f) => f.code)).not.toContain("endnotes_not_read");
  });

  it("handles malformed xlsx cell refs, bad mergeCell refs, and non-matching formula cells", () => {
    const zip = buildZip([
      {
        name: "xl/worksheets/sheet1.xml",
        content:
          '<cols><col min="0" max="0" hidden="1"/></cols>' +
          '<sheetData><row r="1"><c r="BAD"><f>1</f></c><c r="A1"><f>2</f></c><c r="C1"><v>3</v></c></row></sheetData>' +
          '<mergeCells><mergeCell ref="A1"/></mergeCells>',
      },
    ]);
    const rev = extractOoxml(zip, "xlsx", { review: true }).review!;
    expect(rev.flags.find((f) => f.code === "formula_no_cached_value")?.count).toBe(2);
    expect(rev.flags.find((f) => f.code === "merged_cells")?.severity).toBe("info");
  });

  it("handles pptx non-chart graphicFrames, /ppt/ targets, missing r:id, corrupt presentation.xml and ordered slides", () => {
    const ordered = buildZip([
      {
        name: "ppt/slides/slide1.xml",
        content: "<p:sld><p:graphicFrame><a:tbl/></p:graphicFrame><p:graphicFrame/></p:sld>",
      },
      { name: "ppt/slides/slide2.xml", content: "<p:sld><a:p><a:r><a:t>Two</a:t></a:r></a:p></p:sld>" },
      {
        name: "ppt/presentation.xml",
        content: '<p:presentation><p:sldIdLst><p:sldId id="1"/><p:sldId id="2" r:id="rIdMissing"/><p:sldId id="3" r:id="rId1"/><p:sldId id="4" r:id="rId2"/></p:sldIdLst></p:presentation>',
      },
      {
        name: "ppt/_rels/presentation.xml.rels",
        content:
          '<Relationships><Other/><Relationship Id="rIdBad"/><Relationship Id="rIdOther" Target="theme/theme1.xml"/>' +
          '<Relationship Id="rId1" Target="/ppt/slides/slide1.xml"/><Relationship Id="rId2" Target="slides/slide2.xml"/></Relationships>',
      },
    ]);
    const rev = extractOoxml(ordered, "pptx", { review: true }).review!;
    expect(rev.flags.map((f) => f.code)).toEqual(["table_on_slide"]);

    const corruptPres = buildZip([
      { name: "ppt/slides/slide1.xml", content: "<p:sld/>" },
      { name: "ppt/slides/slide2.xml", content: "<p:sld/>" },
      { name: "ppt/presentation.xml", content: "bad", method: 8, rawData: Buffer.from([1, 2, 3]) },
      { name: "ppt/_rels/presentation.xml.rels", content: "<Relationships/>" },
    ]);
    expect(extractOoxml(corruptPres, "pptx", { review: true }).review!.flags).toEqual([]);
  });

  it("covers stray closing tags, unclosed drawings, empty notes, non-contiguous cells and bare sldId", () => {
    const docxEdge = buildZip([
      { name: "word/document.xml", content: "<w:p></w:del><w:drawing><w:r><w:t>Unclosed</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:tbl><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>" },
      { name: "word/footnotes.xml", content: "<w:footnotes><w:footnote/></w:footnotes>" },
      { name: "word/header1.xml", content: "<w:hdr><w:p><w:r><w:t>H1</w:t></w:r></w:p></w:hdr>" },
      { name: "word/header2.xml", content: "<w:hdr><w:p><w:r><w:t>H2</w:t></w:r></w:p></w:hdr>" },
    ]);
    const dRev = extractOoxml(docxEdge, "docx", { review: true }).review!;
    expect(dRev.flags.filter((f) => f.code === "headers_footers_not_read")).toHaveLength(2);

    const xlsxEdge = buildZip([
      {
        name: "xl/worksheets/sheet1.xml",
        content:
          '<cols><col min="2" max="4" hidden="1"/><col min="2" max="3" hidden="1"/><col min="3" max="3" hidden="1"/><col min="7" hidden="1"/></cols>' +
          '<sheetData><row r="1" hidden="1"><c r="A0"><f>0</f></c><c r="A1"><f>1</f></c><c r="C1"><f>2</f></c><c r="E1"><f>3</f></c><c r="G1"><f>4</f></c><c r="I1"><f>5</f></c><c r="K1"><f>6</f></c><c r="L1"/></row><row><c/></row><row r="5" hidden="1"/><row r="6" hidden="1"/></sheetData>',
      },
    ]);
    const xRev = extractOoxml(xlsxEdge, "xlsx", { review: true }).review!;
    expect(xRev.flags.find((f) => f.code === "formula_no_cached_value")?.samples).toHaveLength(5);
    expect(xRev.flags.find((f) => f.code === "hidden_columns")?.samples[0]).toMatchObject({ columns: "B:D" });

    const pptxEdge = buildZip([
      { name: "ppt/slides/slide1.xml", content: "<p:sld/>" },
      { name: "ppt/slides/slide2.xml", content: "<p:sld/>" },
      { name: "ppt/presentation.xml", content: "<p:presentation><p:sldIdLst><p:sldId/></p:sldIdLst></p:presentation>" },
      { name: "ppt/_rels/presentation.xml.rels", content: "<Relationships/>" },
    ]);
    expect(extractOoxml(pptxEdge, "pptx", { review: true }).review!.flags).toEqual([]);
  });

  it("covers fast-scanner boundary cases in docx and xlsx", () => {
    const docxSpan = buildZip([
      {
        name: "word/document.xml",
        content:
          "<w:body><w:tblPr/><w:altChunkX/><w:sdtPr/><w:ins/>" +
          "</w:p><w:p><w:del>x</w:del></w:del><w:p/></w:p>" +
          "<w:p><w:r><w:t>ok</w:t></w:r></w:p></w:body>",
      },
    ]);
    const dRev = extractOoxml(docxSpan, "docx", { review: true }).review!;
    expect(dRev.flags.map((f) => f.code)).toContain("tracked_deletions");
    expect(dRev.flags.map((f) => f.code)).not.toContain("alt_chunk");
    expect(dRev.flags.map((f) => f.code)).not.toContain("content_controls");

    const xlsxQuotes = buildZip([
      {
        name: "xl/worksheets/sheet1.xml",
        content:
          '<sheetData><row r="1">' +
          '<c r="A1" t="e"><v>#REF!</v></c>' +
          "<c r=\"B1\" t='e'><v>#N/A</v></c>" +
          '<c r="C1" t="e"><v>#VALUE!</v></c>' +
          '<c r="D1"><v>plain</v></c>' +
          "</row></sheetData>",
      },
    ]);
    const xRev = extractOoxml(xlsxQuotes, "xlsx", { review: true }).review!;
    expect(xRev.flags.find((f) => f.code === "formula_error_value")?.count).toBe(3);

    const docxOutsideOnly = buildZip([{ name: "word/document.xml", content: "<w:body><w:ins/><w:p><w:r><w:t>x</w:t></w:r></w:p><w:p attr" }]);
    expect(extractOoxml(docxOutsideOnly, "docx", { review: true }).review!.flags).toEqual([]);

    const xlsxTagEdge = buildZip([
      { name: "xl/worksheets/sheet1.xml", content: '<sheetData><row r="1"><c r="A1"><foo/></c><c r="B1" attr' },
    ]);
    expect(extractOoxml(xlsxTagEdge, "xlsx", { review: true }).review!.flags).toEqual([]);
  });
});
