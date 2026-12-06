/** Tests for the output limit: exact cuts, no split emoji, no malformed text. */
import { describe, expect, it } from "vitest";
import { extractOoxml } from "../src/index.js";
import { assembleText } from "../src/output.js";
import { buildZip } from "./helpers/zip.js";

/** True when `text` has no unpaired surrogate half. */
function isWellFormed(text: string): boolean {
  return !/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/.test(text);
}

/** Extract a one-paragraph docx whose text is `text`, with the output limit `maxOutputChars`. */
function docx(text: string, maxOutputChars: number): ReturnType<typeof extractOoxml> {
  const xml = `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  return extractOoxml(buildZip([{ name: "word/document.xml", content: xml }]), "docx", { maxOutputChars });
}

describe("assembleText", () => {
  it("joins chunks, collapses blank lines and trims the ends", () => {
    expect(assembleText(["\n\na", "", "", "b\n\n"], undefined)).toEqual({ text: "a\n\nb", truncated: false });
  });

  it("cuts at the limit and says so, and leaves text that fits alone", () => {
    expect(assembleText(["abcdef"], 4)).toEqual({ text: "abcd", truncated: true });
    expect(assembleText(["abcdef"], 6)).toEqual({ text: "abcdef", truncated: false });
    expect(assembleText(["abcdef"], 7)).toEqual({ text: "abcdef", truncated: false });
  });

  it("steps back one unit rather than split a surrogate pair", () => {
    expect(assembleText(["ab\u{1f642}cd"], 3)).toEqual({ text: "ab", truncated: true });
    expect(assembleText(["ab\u{1f642}cd"], 4)).toEqual({ text: "ab\u{1f642}", truncated: true });
    expect(assembleText(["\u{1f642}"], 1)).toEqual({ text: "", truncated: true });
  });

  it("treats a negative or fractional limit as the nearest whole number at or above zero", () => {
    expect(assembleText(["abc"], -5)).toEqual({ text: "", truncated: true });
    expect(assembleText(["abc"], 0)).toEqual({ text: "", truncated: true });
    expect(assembleText(["abc"], 1.9)).toEqual({ text: "a", truncated: true });
    expect(assembleText([""], 0)).toEqual({ text: "", truncated: false });
  });
});

describe("maxOutputChars on a whole extraction", () => {
  const text = "a\u{1f642}b\u{1f468}\u200d\u{1f469}\u{1f4a9}\u0301c\u{10ffff}d";

  it("returns a prefix that is well-formed, at most the limit and at most one unit short, for every limit", () => {
    const full = docx(text, text.length + 5).text;
    expect(full).toBe(text);
    for (let limit = 0; limit <= full.length + 1; limit++) {
      const result = docx(text, limit);
      expect(isWellFormed(result.text)).toBe(true);
      expect(full.startsWith(result.text)).toBe(true);
      expect(result.text.length).toBeLessThanOrEqual(limit);
      expect(result.text.length).toBeGreaterThanOrEqual(Math.min(limit, full.length) - 1);
      expect(result.truncated).toBe(limit < full.length);
    }
  });
});
