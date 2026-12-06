/** Tests for .pptx extraction. */
import { describe, expect, it } from "vitest";
import { extractOoxmlText } from "../src/index.js";
import { buildZip } from "./helpers/zip.js";

/** XML for a slide or notes part holding the given paragraphs. */
function part(...paragraphs: string[]): string {
  return `<p:sld>${paragraphs.map((p) => `<a:p><a:r><a:t>${p}</a:t></a:r></a:p>`).join("")}</p:sld>`;
}

describe("pptx", () => {
  it("reads slide text and speaker notes", () => {
    const zip = buildZip([
      { name: "ppt/slides/slide1.xml", content: part("Slide one"), method: 8 },
      { name: "ppt/notesSlides/notesSlide1.xml", content: part("Speaker note") },
    ]);
    expect(extractOoxmlText(zip, "pptx")).toBe("Slide one\nSpeaker note");
  });

  it("orders slides numerically and puts each slide's notes right after it", () => {
    const zip = buildZip([
      { name: "ppt/slides/slide10.xml", content: part("TEN") },
      { name: "ppt/notesSlides/notesSlide2.xml", content: part("TWO notes") },
      { name: "ppt/slides/slide2.xml", content: part("TWO") },
      { name: "ppt/notesSlides/notesSlide10.xml", content: part("TEN notes") },
    ]);
    expect(extractOoxmlText(zip, "pptx")).toBe("TWO\nTWO notes\nTEN\nTEN notes");
  });

  it("puts each paragraph on its own line and turns <a:br/> into a line break", () => {
    const xml = "<p:sld><a:p><a:r><a:t>a</a:t></a:r><a:br/><a:r><a:t>b</a:t></a:r></a:p><a:p><a:r><a:t>c</a:t></a:r></a:p></p:sld>";
    const zip = buildZip([{ name: "ppt/slides/slide1.xml", content: xml }]);
    expect(extractOoxmlText(zip, "pptx")).toBe("a\nb\nc");
  });

  it("ignores layouts, masters and non-slide parts", () => {
    const zip = buildZip([
      { name: "ppt/slideLayouts/slideLayout1.xml", content: part("layout") },
      { name: "ppt/slides/slide1.xml", content: part("real") },
    ]);
    expect(extractOoxmlText(zip, "pptx")).toBe("real");
  });
});
