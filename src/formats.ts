/**
 * Per-format knowledge: which archive parts hold text, and how to turn each
 * part's XML into plain text.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { OoxmlFormat } from "./types.js";
import { sheetText } from "./sheet.js";
import { outerBlocks } from "./wordml.js";
import { blocks, joinedText, removeElements, tokenText } from "./xml.js";

// Attribute runs are `[^<>]*`, not `[^>]*`, so a failed match stops at the next
// tag instead of rescanning the rest of the part (which would be quadratic).
//
// `<w:br w:type="page"/>` is a break with attributes, so breaks accept them. `<w:tab/>` does
// not: `<w:tab w:val="left" w:pos="720"/>` inside paragraph properties defines a tab stop,
// not a tab character.
//
// A text box is a paragraph inside a paragraph. Its start and every paragraph end inside the outer
// paragraph read as line breaks, so the box's text sits on its own line(s) instead of running into the words
// around it ("Floating text boxA square shape..."). The outer paragraph's own end tag is the last one; wordText drops its break.
const WORD_TOKENS =
  /<w:t(?:\s[^<>]*)?>(?<text>[^<]*)<\/w:t>|<w:tab\s*\/>(?<tab>)|(?:<w:(?:br|cr)(?:\s[^<>]*)?\/?>|<\/w:p>|<w:txbxContent(?:\s[^<>]*)?>)(?<br>)/g;
const SLIDE_TOKENS = /<a:t(?:\s[^<>]*)?>(?<text>[^<]*)<\/a:t>|<a:br(?:\s[^<>]*)?\/?>(?<br>)/g;

/** Sort key: parts are read in ascending order. */
export type PartOrder = readonly [number, number, string];

/** The xlsx shared-strings table: read first, never emitted as text. */
export interface SharedStringsPart {
  kind: "shared-strings";
  order: PartOrder;
}

/** A part whose XML becomes text. */
export interface TextPart {
  kind: "text";
  order: PartOrder;
  /**
   * Convert the part's XML to text, given the shared strings read so far and the most text the part
   * may produce. Returns `null` when the text would be longer than that.
   */
  toText: (xml: string, shared: readonly string[], maxChars: number, onPaddingCapped?: () => void) => string | null;
}

/** An archive part that holds text, and how to read it. */
export type PartKind = SharedStringsPart | TextPart;

/** The number captured by `pattern`'s first group when it matches `name`, else `null`. */
function numberIn(pattern: RegExp, name: string): number | null {
  const match = pattern.exec(name);
  return match ? Number(match[1]) : null;
}

const WORKSHEETS = "xl/worksheets/";

/**
 * The reading-order number of a worksheet part, or `null` when `name` is not one. Excel names worksheets
 * `sheet1.xml`, `sheet2.xml`, and so on; other writers use `sheet.xml` (number 0), `Sheet1.xml` or `data2.xml`.
 * The number is the digits that end the file name. Scanned by hand: an archive entry name can be 64 KiB long,
 * and a regular expression over it that backtracks would be quadratic.
 */
const ASCII_ZERO = 48;
const ASCII_NINE = 57;

function isAsciiDigit(code: number): boolean {
  return code >= ASCII_ZERO && code <= ASCII_NINE;
}

function worksheetNumber(name: string): number | null {
  if (!name.startsWith(WORKSHEETS) || !name.endsWith(".xml")) return null;
  const base = name.slice(WORKSHEETS.length, -".xml".length);
  if (base === "" || base.includes("/")) return null;
  let digits = base.length;
  while (digits > 0 && isAsciiDigit(base.charCodeAt(digits - 1))) digits -= 1;
  return digits === base.length ? 0 : Number(base.slice(digits));
}

// Tracked changes: text a reviewer deleted (`w:del`) or moved away (`w:moveFrom`) is inside these
// elements, with its runs still written as ordinary `w:t`. Word shows it struck through; accepting
// all changes removes it. Inserted and moved-to text (`w:ins`, `w:moveTo`) is kept.
const TRACKED_DELETIONS = ["w:del", "w:moveFrom"];
// Ruby (furigana, pinyin): `w:rt` holds the pronunciation guide set above the base text in `w:rubyBase`.
// Read as text it would be glued to the base ("とうきょう東京"), which no search for either would find.
const NOT_BODY_TEXT = [...TRACKED_DELETIONS, "w:rt"];

/**
 * Text of a Word document part, as if every tracked change were accepted: one line per paragraph, tabs and
 * breaks kept. Pronunciation guides above ruby text are left out.
 */
function wordText(xml: string): string {
  const accepted = NOT_BODY_TEXT.reduce((current, tag) => removeElements(current, tag), xml);
  return outerBlocks(accepted, "w:p")
    .map((paragraph) => tokenText(paragraph, WORD_TOKENS).slice(0, -1))
    .join("\n");
}

/** Text of a slide or notes part: one line per paragraph. */
function slideText(xml: string): string {
  return blocks(xml, "a:p")
    .map((paragraph) => tokenText(paragraph, SLIDE_TOKENS))
    .join("\n");
}

/** The strings of an xlsx shared-strings table, with rich-text runs joined. */
export function sharedStringTable(xml: string): string[] {
  return blocks(xml, "si").map((item) => joinedText(removeElements(item, "rPh")));
}

/**
 * Describe how to read an archive part for a format, or `null` when the part
 * holds no text we extract.
 *
 * @param format - The document format.
 * @param name - The part's path inside the archive.
 */
function classifyXlsxPart(name: string): PartKind | null {
  if (name === "xl/sharedStrings.xml") return { kind: "shared-strings", order: [0, 0, name] };
  const sheet = worksheetNumber(name);
  return sheet === null ? null : { kind: "text", order: [1, sheet, name], toText: sheetText };
}

function classifyPptxPart(name: string): PartKind | null {
  const slide = numberIn(/^ppt\/slides\/slide(\d+)\.xml$/, name);
  if (slide !== null) return { kind: "text", order: [slide, 0, name], toText: slideText };
  const notes = numberIn(/^ppt\/notesSlides\/notesSlide(\d+)\.xml$/, name);
  return notes === null ? null : { kind: "text", order: [notes, 1, name], toText: slideText };
}

/** Describe how to read an archive part for a format, or `null` when it holds no extracted text. */
export function classifyPart(format: OoxmlFormat, name: string): PartKind | null {
  if (format === "docx") return name === "word/document.xml" ? { kind: "text", order: [0, 0, name], toText: wordText } : null;
  return format === "xlsx" ? classifyXlsxPart(name) : classifyPptxPart(name);
}

/** Compare two parts by their `order` key. */
export function compareParts(a: PartOrder, b: PartOrder): number {
  return a[0] - b[0] || a[1] - b[1] || a[2].localeCompare(b[2]);
}
