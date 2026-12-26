/**
 * Tests for hostile and unusual inputs a document parser must survive with a
 * clear, observable outcome: zip bombs, path-traversal names, XXE and entity
 * expansion, deep nesting, malformed and encrypted files, and huge parts.
 */
import { deflateRawSync } from "node:zlib";
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText } from "../src/index.js";
import { describeScaling, fastestMs, HOSTILE_CEILING_MS, linearRatioLimit, measureScaling } from "./helpers/timing.js";
import { buildZip } from "./helpers/zip.js";

const MIB = 1024 * 1024;

/**
 * Checks that hostile input is handled in time that grows linearly with its size.
 *
 * `build(units)` makes the input. The time for `large` units is compared with the
 * time for a quarter of them (see helpers/timing.ts), so a busy machine does not
 * fail the test, while quadratic growth (about 16x for 4x the input) does. A
 * generous ceiling catches a hang. `check` asserts the outcome on the large input.
 */
function expectLinear(build: (units: number) => Uint8Array, large: number, run: (zip: Uint8Array) => unknown, check: () => void): void {
  const small = build(large / 4);
  const big = build(large);
  const scaling = measureScaling(() => run(small), () => run(big));
  check();
  expect(scaling.ratio, describeScaling(scaling)).toBeLessThan(linearRatioLimit(4));
  expect(scaling.largeMs).toBeLessThan(HOSTILE_CEILING_MS);
}

/** Word body with one paragraph of `text`. */
function doc(text: string): string {
  return `<w:document><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`;
}

/** An OLE compound file header, as used by password-protected and legacy Office files. */
function oleFile(): Buffer {
  return Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), Buffer.alloc(504)]);
}

describe("zip bombs", () => {
  it("skips a 256 MiB deflate bomb and says size-limit", () => {
    const bomb = buildZip([
      { name: "word/document.xml", content: "x", method: 8, declaredSize: 1, rawData: deflateRawSync(Buffer.alloc(256 * MIB, 0x41)) },
    ]);
    expect(bomb.length).toBeLessThan(MIB);
    let result = extractOoxml(new Uint8Array(0), "docx");
    // Inflation stops at the size budget, so the time does not grow with the bomb's
    // expanded size. Only a generous ceiling is checked (helpers/timing.ts).
    expect(fastestMs(() => (result = extractOoxml(bomb, "docx")))).toBeLessThan(HOSTILE_CEILING_MS);
    expect(result).toMatchObject({ text: "", skippedEntries: [{ name: "word/document.xml", reason: "size-limit" }] });
  });

  it("bounds many moderately sized parts by the total uncompressed budget", () => {
    const part = "<a:p><a:r><a:t>" + "s".repeat(2 * MIB) + "</a:t></a:r></a:p>";
    const slides = Array.from({ length: 20 }, (_, i) => ({ name: `ppt/slides/slide${String(i + 1)}.xml`, content: part, method: 8 }));
    const result = extractOoxml(buildZip(slides), "pptx");
    expect(result.skippedEntries.length).toBeGreaterThan(0);
    expect(result.skippedEntries.every((entry) => entry.reason === "size-limit")).toBe(true);
    expect(result.text.length).toBeLessThanOrEqual(16 * MIB);
  });

  it("skips a part whose compression ratio exceeds maxCompressionRatio when that option is set", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("A".repeat(4 * MIB)), method: 8 }]);
    const result = extractOoxml(zip, "docx", { maxCompressionRatio: 200 });
    expect(result).toMatchObject({ text: "", skippedEntries: [{ name: "word/document.xml", reason: "compression-ratio" }] });
  });

  it("does not apply a ratio limit by default, because legitimate XML can compress 1,000:1", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("A".repeat(4 * MIB)), method: 8 }]);
    expect(extractOoxml(zip, "docx").skippedEntries).toEqual([]);
  });

  it("keeps small, highly compressible parts even with a low ratio limit", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("A".repeat(1000)), method: 8 }]);
    expect(extractOoxmlText(zip, "docx", { maxCompressionRatio: 2 })).toBe("A".repeat(1000));
  });

  it("measures the ratio from inflated bytes, not the declared size", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("A".repeat(4 * MIB)), method: 8, declaredSize: 100 }]);
    expect(extractOoxml(zip, "docx", { maxCompressionRatio: 200 }).skippedEntries).toEqual([
      { name: "word/document.xml", reason: "compression-ratio" },
    ]);
  });
});

describe("path traversal in entry names", () => {
  it.each([
    "../word/document.xml",
    "../../word/document.xml",
    "/word/document.xml",
    "word\\document.xml",
    "./word/document.xml",
    "word/../word/document.xml",
  ])("ignores %j and never reads its content", (name) => {
    const zip = buildZip([
      { name, content: doc("EVIL") },
      { name: "word/document.xml", content: doc("good") },
    ]);
    expect(extractOoxml(zip, "docx")).toMatchObject({ text: "good", skippedEntries: [] });
  });
});

describe("XML entities", () => {
  it("never resolves an external entity (XXE)", () => {
    const xml = '<?xml version="1.0"?><!DOCTYPE w [<!ENTITY xxe SYSTEM "file:///etc/hostname">]>' + doc("&xxe;");
    expect(extractOoxmlText(buildZip([{ name: "word/document.xml", content: xml }]), "docx")).toBe("&xxe;");
  });

  it("leaves a billion-laughs expansion inert", () => {
    let dtd = '<!DOCTYPE lolz [<!ENTITY lol "lol">';
    for (let i = 1; i <= 9; i++) {
      const prev = i === 1 ? "lol" : `lol${String(i - 1)}`;
      dtd += `<!ENTITY lol${String(i)} "${`&${prev};`.repeat(10)}">`;
    }
    const zip = buildZip([{ name: "word/document.xml", content: `<?xml version="1.0"?>${dtd}]>${doc("&lol9;")}`, method: 8 }]);
    let text = "";
    // The entities are never expanded, so the work is reading the DTD once.
    expect(fastestMs(() => (text = extractOoxmlText(zip, "docx")))).toBeLessThan(HOSTILE_CEILING_MS);
    expect(text).toBe("&lol9;");
  });
});

describe("deeply nested XML", () => {
  it("reads text inside 100,000 nested elements without recursing, in linear time", () => {
    const build = (depth: number): Uint8Array => {
      const xml = `<w:document>${"<w:x>".repeat(depth)}<w:p><w:r><w:t>deep</w:t></w:r></w:p>${"</w:x>".repeat(depth)}</w:document>`;
      return buildZip([{ name: "word/document.xml", content: xml, method: 8 }]);
    };
    let text = "";
    expectLinear(build, 100_000, (zip) => (text = extractOoxmlText(zip, "docx")), () => {
      expect(text).toBe("deep");
    });
  });

  it("handles 100,000 nested unclosed elements in linear time", () => {
    const build = (depth: number): Uint8Array => buildZip([{ name: "word/document.xml", content: "<w:p>".repeat(depth), method: 8 }]);
    let resultText = "";
    expectLinear(build, 100_000, (zip) => (resultText = extractOoxml(zip, "docx").text), () => {
      expect(resultText).toBe("");
    });
  });
});

describe("malformed and encrypted files", () => {
  it("reports a password-protected or legacy Office container (OLE) as encrypted", () => {
    expect(extractOoxml(oleFile(), "docx")).toMatchObject({ text: "", emptyReason: "encrypted" });
  });

  it("reports input that is not a ZIP archive", () => {
    expect(extractOoxml(Buffer.from("%PDF-1.7 not a zip"), "docx").emptyReason).toBe("not-a-zip");
    expect(extractOoxml(new Uint8Array(0), "docx").emptyReason).toBe("not-a-zip");
  });

  it("reports an archive with no parts for the requested format", () => {
    const xlsx = buildZip([{ name: "xl/worksheets/sheet1.xml", content: "<row><c><v>1</v></c></row>" }]);
    expect(extractOoxml(xlsx, "docx")).toMatchObject({ text: "", emptyReason: "no-text-parts" });
  });

  it("reports a truncated archive that lists no readable entries as having no text parts", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("cut") }]);
    const result = extractOoxml(zip.subarray(0, 20), "docx");
    expect(result.text).toBe("");
    expect(result.emptyReason).toBe("no-text-parts");
  });

  it("does not set emptyReason when text was extracted", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("text") }]);
    expect(extractOoxml(zip, "docx")).not.toHaveProperty("emptyReason");
  });

  it("does not set emptyReason for a genuinely empty document", () => {
    const zip = buildZip([{ name: "word/document.xml", content: "<w:document><w:body><w:p/></w:body></w:document>" }]);
    expect(extractOoxml(zip, "docx")).toMatchObject({ text: "" });
    expect(extractOoxml(zip, "docx")).not.toHaveProperty("emptyReason");
  });

  it("lists an encrypted ZIP entry as skipped with reason encrypted", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("secret"), flags: 1 }]);
    expect(extractOoxml(zip, "docx")).toMatchObject({
      text: "",
      skippedEntries: [{ name: "word/document.xml", reason: "encrypted" }],
    });
    expect(extractOoxml(zip, "docx")).not.toHaveProperty("emptyReason");
  });

  it("tells onIncomplete callers about an empty result that has a reason", () => {
    const calls: unknown[] = [];
    extractOoxmlText(oleFile(), "docx", { onIncomplete: (result) => calls.push(result) });
    expect(calls).toHaveLength(1);
  });

  it.each([null, undefined, "text", 42])("returns empty text instead of throwing for non-byte input %j", (input) => {
    const result = extractOoxml(input as unknown as Uint8Array, "docx");
    expect(result).toMatchObject({ text: "", emptyReason: "not-a-zip" });
  });

  it("reads an ArrayBuffer, and a ZIP that has bytes before its first entry", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("buffer") }]);
    const copy = Uint8Array.from(zip);
    expect(extractOoxmlText(copy.buffer as unknown as Uint8Array, "docx")).toBe("buffer");
    const prefixed = Buffer.concat([Buffer.from("MZ stub"), zip, Buffer.from("tail")]);
    // Offsets no longer point at the entries, but the end record shows it is a ZIP.
    // The stale directory cannot be walked, so the result is incomplete rather than "no text parts".
    expect(extractOoxml(prefixed, "docx")).toMatchObject({ text: "", directoryIncomplete: true });
    expect(extractOoxml(prefixed, "docx")).not.toHaveProperty("emptyReason");
  });

  it("accepts null options as no options", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("opts") }]);
    expect(extractOoxmlText(zip, "docx", null as unknown as undefined)).toBe("opts");
  });
});

describe("huge single parts", () => {
  it("reads a stored part just under the budget", () => {
    const body = "word ".repeat(2_800_000);
    const zip = buildZip([{ name: "word/document.xml", content: doc(body.trim()), method: 0 }]);
    const result = extractOoxml(zip, "docx");
    expect(result.skippedEntries).toEqual([]);
    expect(result.text.startsWith("word word")).toBe(true);
  });

  it("skips a stored part over the budget with size-limit", () => {
    const zip = buildZip([{ name: "word/document.xml", content: doc("x".repeat(16 * MIB + 1)), method: 0 }]);
    expect(extractOoxml(zip, "docx").skippedEntries).toEqual([{ name: "word/document.xml", reason: "size-limit" }]);
  });
});

describe("review red-team: hostile archives", () => {
  it("survives 64 KiB entry names, zip-slip names, duplicate names and lying declared sizes with review: true", () => {
    const longName = "word/media/" + "a".repeat(60_000) + ".png";
    const zip = buildZip([
      { name: "../word/document.xml", content: doc("EVIL") },
      { name: "word/document.xml", content: doc("good") },
      { name: "word/document.xml", content: doc("dup") },
      { name: longName, content: Buffer.from([1, 2, 3]), declaredSize: 123_456 },
    ]);
    const result = extractOoxml(zip, "docx", { review: true });
    expect(result.text).toBe("good");
    expect(result.review?.flags.map((f) => f.code)).toContain("duplicate_part");
    expect(result.review?.flags.map((f) => f.code)).toContain("embedded_image");
  });

  it("handles 300,000-deep nesting with review: true in linear time", () => {
    const build = (depth: number): Uint8Array => {
      const xml = "<w:document>" + "<w:x>".repeat(depth) + "<w:p><w:r><w:t>deep</w:t></w:r></w:p>" + "</w:x>".repeat(depth) + "</w:document>";
      return buildZip([{ name: "word/document.xml", content: xml, method: 8 }]);
    };
    let text = "";
    expectLinear(build, 300_000, (zip) => (text = extractOoxml(zip, "docx", { review: true }).text), () => {
      expect(text).toBe("deep");
    });
  });
});
