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

/** Input bundle for {@link scanDocxReview}. */
export interface DocxReviewInput {
  readonly zip: Buffer;
  readonly entries: readonly ZipEntryMeta[];
  readonly documentXml: string | null;
  readonly collector: ReviewCollector;
  readonly reader: ReviewXmlReader;
}

const DOC_PART = "word/document.xml";
const HAS_TEXT = /<w:t(?:\s[^<>]*)?>[^<]+<\/w:t>/;
const HEADER_FOOTER = /^word\/(?:header|footer)\d*\.xml$/;
const PARA_TRIGGER = /<w:(?:ins|moveTo|del|moveFrom|vanish|drawing|pict|object)(?=[\s/>])/g;

function endsName(char: string | undefined): boolean {
  return char === ">" || char === "/" || char === " " || char === "\t" || char === "\n" || char === "\r";
}

function nextStartTag(xml: string, open: string, from: number): number {
  let at = xml.indexOf(open, from);
  while (at !== -1 && !endsName(xml[at + open.length])) {
    at = xml.indexOf(open, at + open.length);
  }
  return at;
}

function isCloseFirst(nextOpen: number, nextClose: number): boolean {
  return nextClose !== -1 && (nextOpen === -1 || nextClose < nextOpen);
}

interface TagScanState {
  nextOpen: number;
  nextClose: number;
  depth: number;
  outerStart: number;
}

function stepUnclosedOpen(xml: string, open: string, state: TagScanState): boolean {
  const end = xml.indexOf(">", state.nextOpen + open.length);
  if (end === -1) return true;
  if (xml[end - 1] !== "/") state.depth += 1;
  state.nextOpen = nextStartTag(xml, open, end + 1);
  return state.depth > 1;
}

function stepUnclosedClose(xml: string, close: string, state: TagScanState): void {
  if (state.depth > 0) state.depth -= 1;
  state.nextClose = xml.indexOf(close, state.nextClose + close.length);
}

function hasUnclosedOrNested(xml: string, tag: string): boolean {
  const open = "<" + tag;
  const close = "</" + tag + ">";
  const firstOpen = nextStartTag(xml, open, 0);
  if (firstOpen === -1) return false;
  const state: TagScanState = { nextOpen: firstOpen, nextClose: xml.indexOf(close), depth: 0, outerStart: -1 };
  while (state.nextOpen !== -1 || state.nextClose !== -1) {
    if (isCloseFirst(state.nextOpen, state.nextClose)) stepUnclosedClose(xml, close, state);
    else if (stepUnclosedOpen(xml, open, state)) return true;
  }
  return state.depth > 0;
}

function stepOuterClose(close: string, state: TagScanState, visit: (start: number, end: number) => void): void {
  if (state.depth > 0) {
    state.depth -= 1;
    if (state.depth === 0) visit(state.outerStart, state.nextClose + close.length);
  }
  state.nextClose = state.nextClose + close.length;
}

function stepOuterOpen(xml: string, open: string, state: TagScanState, visit: (start: number, end: number) => void): boolean {
  const end = xml.indexOf(">", state.nextOpen + open.length);
  if (end === -1) return false;
  if (xml[end - 1] === "/") {
    if (state.depth === 0) visit(state.nextOpen, end + 1);
  } else {
    if (state.depth === 0) state.outerStart = state.nextOpen;
    state.depth += 1;
  }
  state.nextOpen = nextStartTag(xml, open, end + 1);
  return true;
}

function visitOuterSpans(xml: string, tag: string, visit: (start: number, end: number) => void): void {
  const open = "<" + tag;
  const close = "</" + tag + ">";
  const firstOpen = nextStartTag(xml, open, 0);
  const state: TagScanState = { nextOpen: firstOpen, nextClose: firstOpen === -1 ? -1 : xml.indexOf(close), depth: 0, outerStart: -1 };
  while (state.nextOpen !== -1 || state.nextClose !== -1) {
    if (isCloseFirst(state.nextOpen, state.nextClose)) {
      stepOuterClose(close, state, visit);
      state.nextClose = xml.indexOf(close, state.nextClose);
    } else if (!stepOuterOpen(xml, open, state, visit)) {
      break;
    }
  }
}

function countMatches(text: string, pattern: RegExp): number {
  return text.match(pattern)?.length ?? 0;
}

function hasActiveVanish(paragraph: string): boolean {
  if (!paragraph.includes("<w:vanish")) return false;
  for (const match of paragraph.matchAll(/<w:vanish(\s[^<>]*)?\/?>/g)) {
    const val = attribute(match[1] ?? "", "w:val");
    if (val === undefined) return true;
    const lower = val.toLowerCase();
    if (lower !== "0" && lower !== "false") return true;
  }
  return false;
}

function countFloatingTag(paragraph: string, tag: string): { count: number; textless: boolean } {
  if (!paragraph.includes("<" + tag)) return { count: 0, textless: false };
  let count = 0;
  let textless = false;
  for (const item of elements(paragraph, tag)) {
    count += 1;
    if (!HAS_TEXT.test(item.inner ?? "")) textless = true;
  }
  return { count, textless };
}

function scanFloating(paragraph: string, index: number, collector: ReviewCollector): void {
  let count = 0;
  let textless = false;
  for (const tag of ["w:drawing", "w:pict", "w:object"]) {
    const part = countFloatingTag(paragraph, tag);
    count += part.count;
    if (part.textless) textless = true;
  }
  if (count > 0) {
    collector.add("floating_content", DOC_PART, { format: "docx", part: DOC_PART, paragraph: index }, { count, severity: textless ? "warn" : "info" });
  }
}

function scanParagraph(paragraph: string, index: number, collector: ReviewCollector): void {
  const loc = { format: "docx" as const, part: DOC_PART, paragraph: index };
  const ins = countMatches(paragraph, /<w:(?:ins|moveTo)(?=[\s/>])/g);
  if (ins > 0) collector.add("tracked_insertions", DOC_PART, loc, { count: ins });
  const del = countMatches(paragraph, /<w:(?:del|moveFrom)(?=[\s/>])/g);
  if (del > 0) collector.add("tracked_deletions", DOC_PART, loc, { count: del });
  if (hasActiveVanish(paragraph)) collector.add("hidden_text", DOC_PART, loc);
  scanFloating(paragraph, index, collector);
}

function nextParaTrigger(xml: string, from: number): number {
  PARA_TRIGGER.lastIndex = from;
  const match = PARA_TRIGGER.exec(xml);
  return match === null ? -1 : match.index;
}

function advanceTrigger(xml: string, hit: number, start: number): number {
  let cur = hit;
  while (cur !== -1 && cur < start) cur = nextParaTrigger(xml, cur + 1);
  return cur;
}

function scanParagraphs(xml: string, collector: ReviewCollector): void {
  let nextHit = nextParaTrigger(xml, 0);
  if (nextHit === -1) return;
  let index = 0;
  visitOuterSpans(xml, "w:p", (start, end) => {
    index += 1;
    if (nextHit === -1 || nextHit >= end) return;
    nextHit = advanceTrigger(xml, nextHit, start);
    if (nextHit === -1 || nextHit >= end) return;
    scanParagraph(xml.slice(start, end), index, collector);
    nextHit = nextParaTrigger(xml, end);
  });
}

function advanceIndex(xml: string, needle: string, pos: number, start: number): number {
  let cur = pos;
  while (cur !== -1 && cur < start) cur = xml.indexOf(needle, cur + needle.length);
  return cur;
}

function scanTables(xml: string, collector: ReviewCollector): void {
  if (!xml.includes("<w:tbl")) return;
  let nextGrid = xml.indexOf("<w:gridSpan");
  let nextMerge = xml.indexOf("<w:vMerge");
  let tableIndex = 0;
  visitOuterSpans(xml, "w:tbl", (start, end) => {
    tableIndex += 1;
    nextGrid = advanceIndex(xml, "<w:gridSpan", nextGrid, start);
    nextMerge = advanceIndex(xml, "<w:vMerge", nextMerge, start);
    const hasMerge = (nextGrid !== -1 && nextGrid < end) || (nextMerge !== -1 && nextMerge < end);
    collector.add("table_structure_flattened", DOC_PART, { format: "docx", part: DOC_PART, table: tableIndex }, { severity: hasMerge ? "warn" : "info" });
  });
}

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

function countRealNotes(xml: string, tag: "w:footnote" | "w:endnote"): number {
  let count = 0;
  for (const note of elements(xml, tag)) {
    const type = attribute(note.attrs, "w:type");
    if (type === "separator" || type === "continuationSeparator") continue;
    if (HAS_TEXT.test(note.inner ?? "")) count += 1;
  }
  return count;
}

function scanNotesPart(zip: Buffer, entry: ZipEntryMeta, collector: ReviewCollector, reader: ReviewXmlReader): boolean {
  const xml = reader.readXml(zip, entry, "docx");
  if (xml === null) return false;
  const isFoot = entry.name === "word/footnotes.xml";
  const count = countRealNotes(xml, isFoot ? "w:footnote" : "w:endnote");
  if (count === 0) return false;
  collector.add(isFoot ? "footnotes_not_read" : "endnotes_not_read", entry.name, { format: "docx", part: entry.name }, { count });
  return true;
}

function scanCommentsPart(zip: Buffer, entry: ZipEntryMeta, collector: ReviewCollector, reader: ReviewXmlReader): boolean {
  const xml = reader.readXml(zip, entry, "docx");
  const count = xml === null ? 0 : countMatches(xml, /<w:comment(?=[\s/>])/g);
  if (count > 0) collector.add("comments_present", entry.name, { format: "docx", part: entry.name }, { count });
  return false;
}

function scanHeaderFooterPart(zip: Buffer, entry: ZipEntryMeta, collector: ReviewCollector, reader: ReviewXmlReader): boolean {
  const xml = reader.readXml(zip, entry, "docx");
  if (xml === null || !HAS_TEXT.test(xml)) return false;
  collector.add("headers_footers_not_read", entry.name, { format: "docx", part: entry.name });
  return true;
}

function scanExtraPart(zip: Buffer, entry: ZipEntryMeta, collector: ReviewCollector, reader: ReviewXmlReader): boolean {
  if (entry.name === "word/comments.xml") return scanCommentsPart(zip, entry, collector, reader);
  if (entry.name === "word/footnotes.xml" || entry.name === "word/endnotes.xml") return scanNotesPart(zip, entry, collector, reader);
  if (HEADER_FOOTER.test(entry.name)) return scanHeaderFooterPart(zip, entry, collector, reader);
  return false;
}

/**
 * Run all docx review detectors.
 *
 * @returns True when unread text-bearing docx parts (headers, footers, footnotes, endnotes) contain text.
 */
export function scanDocxReview(input: DocxReviewInput): boolean {
  if (input.documentXml !== null) scanDocumentXml(input.documentXml, input.collector);
  let hasUnreadText = false;
  const seen = new Set<string>();
  for (const entry of input.entries) {
    if (seen.has(entry.name)) continue;
    seen.add(entry.name);
    if (scanExtraPart(input.zip, entry, input.collector, input.reader)) hasUnreadText = true;
  }
  return hasUnreadText;
}
