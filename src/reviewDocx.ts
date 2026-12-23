/**
 * Deterministic review detectors for WordprocessingML (.docx).
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { ReviewXmlReader } from "./reviewBudget.js";
import type { ReviewCollector } from "./reviewCatalog.js";
import { attribute, elements } from "./xml.js";
import type { ZipEntryMeta } from "./zip.js";

const DOC_PART = "word/document.xml";
const HAS_TEXT = /<w:t(?:\s[^<>]*)?>[^<]+<\/w:t>/;
const HEADER_FOOTER = /^word\/(?:header|footer)\d*\.xml$/;
const PARA_TRIGGER = /<w:(?:ins|moveTo|del|moveFrom|vanish|drawing|pict|object)(?=[\s/>])/g;

function endsName(char: string | undefined): boolean {
  return char === ">" || char === "/" || char === " " || char === "\t" || char === "\n" || char === "\r";
}

/**
 * True when tag appears nested inside itself or without a matching closing tag.
 * Runs in linear time, jumping directly between occurrences of tag via indexOf.
 */
function hasUnclosedOrNested(xml: string, tag: string): boolean {
  const open = "<" + tag;
  const close = "</" + tag + ">";
  let nextOpen = xml.indexOf(open);
  if (nextOpen === -1) return false;
  let nextClose = xml.indexOf(close);
  let depth = 0;
  while (nextOpen !== -1 || nextClose !== -1) {
    if (isCloseFirst(nextOpen, nextClose)) {
      if (depth > 0) depth -= 1;
      nextClose = xml.indexOf(close, nextClose + close.length);
      continue;
    }
    if (endsName(xml[nextOpen + open.length])) {
      const end = xml.indexOf(">", nextOpen + open.length);
      if (end === -1) return true;
      if (xml[end - 1] !== "/") {
        depth += 1;
        if (depth > 1) return true;
      }
      nextOpen = xml.indexOf(open, end + 1);
    } else {
      nextOpen = xml.indexOf(open, nextOpen + open.length);
    }
  }
  return depth > 0;
}

/** Next valid start tag offset of \`open\` (checking tag-name boundary), or \`-1\`. */
function nextStartTag(xml: string, open: string, from: number): number {
  let at = xml.indexOf(open, from);
  while (at !== -1 && !endsName(xml[at + open.length])) {
    at = xml.indexOf(open, at + open.length);
  }
  return at;
}

/** True when the next closing tag comes before the next opening tag. */
function isCloseFirst(nextOpen: number, nextClose: number): boolean {
  return nextClose !== -1 && (nextOpen === -1 || nextClose < nextOpen);
}

/**
 * Visit every outermost \`<tag>...</tag>\` or self-closing \`<tag/>\` span as \`[start, end)\` offsets.
 * Jumps directly between matching tags via indexOf and allocates no intermediate strings.
 */
function visitOuterSpans(xml: string, tag: string, visit: (start: number, end: number) => void): void {
  const open = "<" + tag;
  const close = "</" + tag + ">";
  let nextOpen = nextStartTag(xml, open, 0);
  let nextClose = nextOpen === -1 ? -1 : xml.indexOf(close);
  let depth = 0;
  let outerStart = -1;
  while (nextOpen !== -1 || nextClose !== -1) {
    if (isCloseFirst(nextOpen, nextClose)) {
      if (depth > 0) {
        depth -= 1;
        if (depth === 0) visit(outerStart, nextClose + close.length);
      }
      nextClose = xml.indexOf(close, nextClose + close.length);
      continue;
    }
    const end = xml.indexOf(">", nextOpen + open.length);
    if (end === -1) break;
    if (xml[end - 1] === "/") {
      if (depth === 0) visit(nextOpen, end + 1);
    } else {
      if (depth === 0) outerStart = nextOpen;
      depth += 1;
    }
    nextOpen = nextStartTag(xml, open, end + 1);
  }
}

/** Count non-overlapping matches of a global regex. */
function countMatches(text: string, pattern: RegExp): number {
  return text.match(pattern)?.length ?? 0;
}

/** True when a paragraph contains an active <w:vanish> (not explicitly turned off). */
function hasActiveVanish(paragraph: string): boolean {
  if (!paragraph.includes("<w:vanish")) return false;
  const pattern = /<w:vanish(\s[^<>]*)?\/?>/g;
  for (const match of paragraph.matchAll(pattern)) {
    const val = attribute(match[1] ?? "", "w:val");
    if (val === undefined) return true;
    const lower = val.toLowerCase();
    if (lower !== "0" && lower !== "false") return true;
  }
  return false;
}

/** Scan floating drawings, pictures and objects inside one paragraph. */
function scanFloating(paragraph: string, index: number, collector: ReviewCollector): void {
  if (!paragraph.includes("<w:drawing") && !paragraph.includes("<w:pict") && !paragraph.includes("<w:object")) return;
  let count = 0;
  let textless = false;
  for (const tag of ["w:drawing", "w:pict", "w:object"]) {
    if (!paragraph.includes("<" + tag)) continue;
    for (const item of elements(paragraph, tag)) {
      count += 1;
      if (!HAS_TEXT.test(item.inner ?? "")) textless = true;
    }
  }
  if (count > 0) {
    collector.add(
      "floating_content",
      DOC_PART,
      { format: "docx", part: DOC_PART, paragraph: index },
      { count, severity: textless ? "warn" : "info" },
    );
  }
}

/** Scan one outer <w:p> paragraph for revision, hidden-text and floating-content signals. */
function scanParagraph(paragraph: string, index: number, collector: ReviewCollector): void {
  const loc = { format: "docx" as const, part: DOC_PART, paragraph: index };
  const ins = countMatches(paragraph, /<w:(?:ins|moveTo)(?=[\s/>])/g);
  if (ins > 0) collector.add("tracked_insertions", DOC_PART, loc, { count: ins });
  const del = countMatches(paragraph, /<w:(?:del|moveFrom)(?=[\s/>])/g);
  if (del > 0) collector.add("tracked_deletions", DOC_PART, loc, { count: del });
  if (hasActiveVanish(paragraph)) collector.add("hidden_text", DOC_PART, loc);
  scanFloating(paragraph, index, collector);
}

/** Next index where a paragraph-level review tag starts at or after \`from\`, or \`-1\`. */
function nextParaTrigger(xml: string, from: number): number {
  PARA_TRIGGER.lastIndex = from;
  const match = PARA_TRIGGER.exec(xml);
  return match === null ? -1 : match.index;
}

/** Scan outer paragraphs, slicing only those that contain a paragraph-level review tag. */
function scanParagraphs(xml: string, collector: ReviewCollector): void {
  let nextHit = nextParaTrigger(xml, 0);
  if (nextHit === -1) return;
  let index = 0;
  visitOuterSpans(xml, "w:p", (start, end) => {
    index += 1;
    if (nextHit === -1 || nextHit >= end) return;
    while (nextHit !== -1 && nextHit < start) nextHit = nextParaTrigger(xml, nextHit + 1);
    if (nextHit !== -1 && nextHit < end) {
      scanParagraph(xml.slice(start, end), index, collector);
      nextHit = nextParaTrigger(xml, end);
    }
  });
}

/** Scan outer tables without allocating table substrings. */
function scanTables(xml: string, collector: ReviewCollector): void {
  if (!xml.includes("<w:tbl")) return;
  let nextGrid = xml.indexOf("<w:gridSpan");
  let nextMerge = xml.indexOf("<w:vMerge");
  let tableIndex = 0;
  visitOuterSpans(xml, "w:tbl", (start, end) => {
    tableIndex += 1;
    while (nextGrid !== -1 && nextGrid < start) nextGrid = xml.indexOf("<w:gridSpan", nextGrid + 11);
    while (nextMerge !== -1 && nextMerge < start) nextMerge = xml.indexOf("<w:vMerge", nextMerge + 9);
    const hasMerge = (nextGrid !== -1 && nextGrid < end) || (nextMerge !== -1 && nextMerge < end);
    collector.add(
      "table_structure_flattened",
      DOC_PART,
      { format: "docx", part: DOC_PART, table: tableIndex },
      { severity: hasMerge ? "warn" : "info" },
    );
  });
}

/** Scan already-inflated word/document.xml. */
function scanDocumentXml(xml: string, collector: ReviewCollector): void {
  if (hasUnclosedOrNested(xml, "w:del") || hasUnclosedOrNested(xml, "w:moveFrom")) {
    collector.add("tracked_change_unresolved", DOC_PART, { format: "docx", part: DOC_PART });
  }
  scanParagraphs(xml, collector);
  if (xml.includes("<w:altChunk")) {
    const altChunks = countMatches(xml, /<w:altChunk(?=[\s/>])/g);
    if (altChunks > 0) collector.add("alt_chunk", DOC_PART, { format: "docx", part: DOC_PART }, { count: altChunks });
  }
  if (xml.includes("<w:sdt")) {
    const sdts = countMatches(xml, /<w:sdt(?=[\s/>])/g);
    if (sdts > 0) collector.add("content_controls", DOC_PART, { format: "docx", part: DOC_PART }, { count: sdts });
  }
  scanTables(xml, collector);
}

/** Count non-separator notes containing text in footnotes or endnotes XML. */
function countRealNotes(xml: string, tag: "w:footnote" | "w:endnote"): number {
  let count = 0;
  for (const note of elements(xml, tag)) {
    const type = attribute(note.attrs, "w:type");
    if (type === "separator" || type === "continuationSeparator") continue;
    if (HAS_TEXT.test(note.inner ?? "")) count += 1;
  }
  return count;
}

/** Scan word/footnotes.xml or word/endnotes.xml for non-separator notes with text. */
function scanNotesPart(
  zip: Buffer,
  entry: ZipEntryMeta,
  collector: ReviewCollector,
  reader: ReviewXmlReader,
): boolean {
  const xml = reader.readXml(zip, entry, "docx");
  if (xml === null) return false;
  const isFoot = entry.name === "word/footnotes.xml";
  const count = countRealNotes(xml, isFoot ? "w:footnote" : "w:endnote");
  if (count === 0) return false;
  collector.add(
    isFoot ? "footnotes_not_read" : "endnotes_not_read",
    entry.name,
    { format: "docx", part: entry.name },
    { count },
  );
  return true;
}

/** Scan one extra docx part (comments, footnotes, endnotes, header or footer). */
function scanExtraPart(
  zip: Buffer,
  entry: ZipEntryMeta,
  collector: ReviewCollector,
  reader: ReviewXmlReader,
): boolean {
  if (entry.name === "word/comments.xml") {
    const xml = reader.readXml(zip, entry, "docx");
    const count = xml === null ? 0 : countMatches(xml, /<w:comment(?=[\s/>])/g);
    if (count > 0) collector.add("comments_present", entry.name, { format: "docx", part: entry.name }, { count });
    return false;
  }
  if (entry.name === "word/footnotes.xml" || entry.name === "word/endnotes.xml") {
    return scanNotesPart(zip, entry, collector, reader);
  }
  if (HEADER_FOOTER.test(entry.name)) {
    const xml = reader.readXml(zip, entry, "docx");
    if (xml === null || !HAS_TEXT.test(xml)) return false;
    collector.add("headers_footers_not_read", entry.name, { format: "docx", part: entry.name });
    return true;
  }
  return false;
}

/**
 * Run all docx review detectors.
 *
 * @returns True when unread text-bearing docx parts (headers, footers, footnotes, endnotes) contain text.
 */
export function scanDocxReview(
  zip: Buffer,
  entries: readonly ZipEntryMeta[],
  documentXml: string | null,
  collector: ReviewCollector,
  reader: ReviewXmlReader,
): boolean {
  if (documentXml !== null) scanDocumentXml(documentXml, collector);
  let hasUnreadText = false;
  const seen = new Set<string>();
  for (const entry of entries) {
    if (seen.has(entry.name)) continue;
    seen.add(entry.name);
    if (scanExtraPart(zip, entry, collector, reader)) hasUnreadText = true;
  }
  return hasUnreadText;
}
