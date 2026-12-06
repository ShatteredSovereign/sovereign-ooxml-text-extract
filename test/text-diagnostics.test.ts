/** Tests for `onIncomplete`: the text-only entry point reports when its text is partial. */
import { describe, expect, it } from "vitest";
import { extractOoxml, extractOoxmlText, type Extraction } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

/** Slide XML containing a single marker string. */
function slide(marker: string): string {
  return `<p:sld><a:p><a:r><a:t>${marker}</a:t></a:r></a:p></p:sld>`;
}

const SLIDES = [1, 2, 3].map((n) => ({ name: `ppt/slides/slide${String(n)}.xml`, content: slide(`s${String(n)}`) }));

/** Run `extractOoxmlText` and collect every diagnostics object it hands to `onIncomplete`. */
function reports(zip: Buffer, options: Parameters<typeof extractOoxmlText>[2] = {}): { text: string; calls: Extraction[] } {
  const calls: Extraction[] = [];
  const text = extractOoxmlText(zip, "pptx", { ...options, onIncomplete: (extraction) => calls.push(extraction) });
  return { text, calls };
}

describe("onIncomplete", () => {
  it("is not called when the whole document was read", () => {
    expect(reports(buildZip(SLIDES)).calls).toEqual([]);
  });

  it("reports the part limit, with the same diagnostics extractOoxml returns", () => {
    const zip = buildZip(SLIDES);
    const { text, calls } = reports(zip, { maxEntries: 2 });
    expect(text).toBe("s1\ns2");
    expect(calls).toEqual([extractOoxml(zip, "pptx", { maxEntries: 2 })]);
    expect(calls[0]?.entryLimitReached).toBe(true);
  });

  it("reports output truncation", () => {
    const { calls } = reports(buildZip(SLIDES), { maxOutputChars: 3 });
    expect(calls).toHaveLength(1);
    expect(calls[0]?.truncated).toBe(true);
  });

  it("reports skipped entries", () => {
    const zip = buildZip([{ name: "ppt/slides/slide1.xml", content: slide("x"), flags: 1 }, SLIDES[1]!]);
    const { text, calls } = reports(zip);
    expect(text).toBe("s2");
    expect(calls).toHaveLength(1);
    expect(calls[0]?.skippedEntries).toEqual([{ name: "ppt/slides/slide1.xml", reason: "encrypted" }]);
  });

  it("is called once, with all causes, before the text is returned", () => {
    const { calls } = reports(buildZip(SLIDES), { maxEntries: 2, maxOutputChars: 1 });
    expect(calls).toHaveLength(1);
    expect(calls[0]).toMatchObject({ truncated: true, entryLimitReached: true });
  });

  it("does not change the text or the limits that are passed through", () => {
    const zip = buildZip(SLIDES);
    expect(extractOoxmlText(zip, "pptx", { maxEntries: 1, onIncomplete: () => undefined })).toBe("s1");
    expect(extractOoxmlText(zip, "pptx")).toBe("s1\ns2\ns3");
  });

  it("lets an error thrown by the callback reach the caller", () => {
    const boom = (): never => {
      throw new Error("boom");
    };
    expect(() => extractOoxmlText(buildZip(SLIDES), "pptx", { maxEntries: 1, onIncomplete: boom })).toThrow("boom");
  });
});
