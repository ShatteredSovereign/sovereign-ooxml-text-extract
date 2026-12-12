/** Tests for entity decoding: same results as a plain replace, without a per-reference memory cost. */
import { describe, expect, it } from "vitest";
import { extractOoxml } from "../src/index.js";
import { decodeEntities } from "../src/xml.js";
import { buildZip } from "./helpers/zip.js";

const NAMED: Readonly<Record<string, string>> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

/** The straightforward implementation decodeEntities replaced: the behaviour to preserve. */
function reference(text: string): string {
  const codePoint = (value: number): string | null =>
    !Number.isInteger(value) || value < 0 || value > 0x10ffff || (value >= 0xd800 && value <= 0xdfff)
      ? null
      : String.fromCodePoint(value);
  return text.replace(/&(?:#(\d+)|#x([0-9a-fA-F]+)|([a-z]+));/g, (whole, dec?: string, hex?: string, name?: string) => {
    if (dec !== undefined) return codePoint(Number.parseInt(dec, 10)) ?? whole;
    if (hex !== undefined) return codePoint(Number.parseInt(hex, 16)) ?? whole;
    return NAMED[name as string] ?? whole;
  });
}

describe("decodeEntities", () => {
  it("decodes the five named entities and numeric references, once", () => {
    expect(decodeEntities("&lt;a&gt; &amp;lt; &quot;q&quot; &apos;s&apos; &#65;&#x42;&#x1F600;")).toBe("<a> &lt; \"q\" 's' AB\u{1f600}");
  });

  it("returns text without an ampersand unchanged", () => {
    expect(decodeEntities("plain text")).toBe("plain text");
    expect(decodeEntities("")).toBe("");
  });

  it("leaves unknown, malformed and invalid references as written", () => {
    for (const text of ["&foo;", "&AMP;", "&;", "&#;", "&#x;", "&#X41;", "&#xD800;", "&#1114112;", "&#", "&amp", "a & b", "&&amp;"]) {
      expect(decodeEntities(text), text).toBe(reference(text));
    }
    expect(decodeEntities("&&amp;")).toBe("&&");
    expect(decodeEntities("&#1114112; &#xD800; &foo;")).toBe("&#1114112; &#xD800; &foo;");
  });

  it("reads leading zeros and astral references like the plain replace does", () => {
    expect(decodeEntities("&#00000000000065;&#x0001F600;")).toBe("A\u{1f600}");
  });

  it("keeps lone surrogates and text around references", () => {
    expect(decodeEntities("\ud800&amp;\udc00 end&")).toBe("\ud800&\udc00 end&");
  });

  it("agrees with the plain replace on random mixes of references and text", () => {
    const atoms = ["&", "&amp;", "&lt;", "&#65;", "&#x41;", "&#0;", "&#xD800;", "&#1114112;", "&#x1F600;", "&foo;", "&#", "&#x", "a", "é", "\u{1f600}", "\ud800", ";", " "];
    let seed = 12345;
    const next = (): number => {
      seed = (Math.imul(seed, 1103515245) + 12345) >>> 0;
      return seed;
    };
    for (let i = 0; i < 5000; i++) {
      let text = "";
      for (let n = next() % 9; n > 0; n--) text += atoms[next() % atoms.length] as string;
      expect(decodeEntities(text), JSON.stringify(text)).toBe(reference(text));
    }
  });

  it("decodes millions of references and long runs of text correctly", () => {
    const many = decodeEntities("&amp;".repeat(2_000_000) + "tail" + "&#x1F600;".repeat(1000));
    expect(many.length).toBe(2_000_000 + 4 + 2000);
    expect(many.startsWith("&&&")).toBe(true);
    expect(many.endsWith("tail" + "\u{1f600}".repeat(1000))).toBe(true);
    const long = "x".repeat(100_000) + "&lt;" + "y".repeat(100_000);
    expect(decodeEntities(long)).toBe("x".repeat(100_000) + "<" + "y".repeat(100_000));
  });
});

describe("a part made of entity references", () => {
  it("extracts the full text of 15 MiB of references from a small archive", () => {
    const xml = "<w:p><w:r><w:t>" + "&amp;".repeat(3 * 1024 * 1024) + "</w:t></w:r></w:p>";
    const result = extractOoxml(buildZip([{ name: "word/document.xml", content: xml }]), "docx");
    expect(result.text.length).toBe(3 * 1024 * 1024);
    expect(result.skippedEntries).toEqual([]);
  });
});
