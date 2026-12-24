/**
 * Nesting-aware reading of WordprocessingML: paragraphs that contain other
 * paragraphs (text boxes), and markup-compatibility alternatives.
 *
 * Internal module: not exported from the package entry point.
 *
 * The general element scan ends an element at its first matching end tag, which
 * is right for elements that never nest. A Word paragraph can contain a text box
 * whose content holds paragraphs of its own, so paragraphs need depth tracking.
 *
 * @packageDocumentation
 */

import { elements } from "./xml.js";

/** One tag found while scanning: where it starts, where it ends, and what kind it is. */
interface TagAt {
  /** Offset of the opening angle bracket. */
  start: number;
  /** Offset just past the closing angle bracket. */
  end: number;
  kind: "open" | "close" | "self";
}

/** A start tag of the wanted name that has no closing angle bracket anywhere after it. */
const CUT_OFF = Symbol("cut-off");

/** True when char may follow a tag name. */
function endsName(char: string | undefined): boolean {
  return char === ">" || char === "/" || char === " " || char === "\t" || char === "\n" || char === "\r";
}

/**
 * The tag named tag that starts at at, or null when at starts something else
 * (text, another tag, or a longer name such as w:pPr for w:p), or CUT_OFF when it is a start tag
 * of that name with no ">" left in the rest of the XML, so no later tag can end either.
 */
function tagAt(xml: string, at: number, tag: string): TagAt | typeof CUT_OFF | null {
  if (xml.startsWith("</" + tag + ">", at)) return { start: at, end: at + tag.length + 3, kind: "close" };
  if (!xml.startsWith("<" + tag, at) || !endsName(xml[at + tag.length + 1])) return null;
  const close = xml.indexOf(">", at + tag.length + 1);
  if (close === -1) return CUT_OFF;
  return { start: at, end: close + 1, kind: xml[close - 1] === "/" ? "self" : "open" };
}

/**
 * Every outermost element named tag, and every self-closing one not inside
 * another, as written. Unlike a first-end-tag scan, an element runs to the end tag that
 * matches its own start tag, so nested elements of the same name stay inside it.
 * An element that is never closed is left out. Runs in linear time.
 */
interface OuterState { depth: number; outerStart: number; found: string[] }

function stepOuterTag(xml: string, t: { kind: "self" | "open" | "close"; start: number; end: number }, st: OuterState): void {
  if (t.kind === "self") {
    if (st.depth === 0) st.found.push(xml.slice(t.start, t.end));
    return;
  }
  if (t.kind === "open") {
    if (st.depth === 0) st.outerStart = t.start;
    st.depth += 1;
    return;
  }
  if (st.depth > 0 && --st.depth === 0) st.found.push(xml.slice(st.outerStart, t.end));
}

/** Find every outermost element named `tag` in linear time, ignoring unclosed tags. */
export function outerBlocks(xml: string, tag: string): string[] {
  const st: OuterState = { depth: 0, outerStart: -1, found: [] };
  let at = xml.indexOf("<");
  while (at !== -1) {
    const t = tagAt(xml, at, tag);
    if (t === CUT_OFF) break;
    if (t !== null) { stepOuterTag(xml, t, st); at = xml.indexOf("<", t.end); }
    else at = xml.indexOf("<", at + 1);
  }
  return st.found;
}

/** Spans of every outermost element named tag, as [start, end) offsets. Same scan as outerBlocks. */
function outerSpans(xml: string, tag: string): [number, number][] {
  const spans: [number, number][] = [];
  const blocks = outerBlocks(xml, tag);
  let cursor = 0;
  for (const block of blocks) {
    const start = xml.indexOf(block, cursor);
    spans.push([start, start + block.length]);
    cursor = start + block.length;
  }
  return spans;
}

/**
 * xml with the mc:Fallback of every mc:AlternateContent removed when that
 * alternative also has an mc:Choice. Word writes a text box twice, once in each,
 * so reading both duplicates its text. A fallback with no choice is kept.
 */
export function dropAlternateFallbacks(xml: string): string {
  if (!xml.includes("<mc:AlternateContent")) return xml;
  let out = "";
  let cursor = 0;
  for (const [start, end] of outerSpans(xml, "mc:AlternateContent")) {
    const alt = xml.slice(start, end);
    out += xml.slice(cursor, start);
    out += elements(alt, "mc:Choice").length > 0 ? removeSpans(alt, "mc:Fallback") : alt;
    cursor = end;
  }
  return out + xml.slice(cursor);
}

/** xml without every outermost element named tag. */
function removeSpans(xml: string, tag: string): string {
  let out = "";
  let cursor = 0;
  for (const [start, end] of outerSpans(xml, tag)) {
    out += xml.slice(cursor, start);
    cursor = end;
  }
  return out + xml.slice(cursor);
}
