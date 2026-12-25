/**
 * Small, regex-based helpers for the XML that Office files contain.
 *
 * Internal module: not exported from the package entry point. The helpers
 * target machine-generated, well-formed Office XML. They are not a general XML
 * parser: no namespaces, CDATA, comments or processing instructions.
 *
 * @packageDocumentation
 */

const NAMED_ENTITIES: ReadonlyMap<string, string> = new Map<string, string>([
  ["amp", "&"],
  ["lt", "<"],
  ["gt", ">"],
  ["quot", '"'],
  ["apos", "'"],
]);

/** Convert a code point to a string, or `null` when it is not a valid code point. */
function fromCodePoint(codePoint: number): string | null {
  if (!Number.isInteger(codePoint) || codePoint < 0 || codePoint > 0x10ffff) return null;
  if (codePoint >= 0xd800 && codePoint <= 0xdfff) return null;
  return String.fromCodePoint(codePoint);
}

// One character reference. Sticky, so it matches only at the position it is aimed at.
const REFERENCE = /&(?:#(\d+)|#x([0-9a-fA-F]+)|([a-z]+));/y;
// Code units turned into a string per call; keeps String.fromCharCode's argument list small.
const UNITS_PER_CHUNK = 8192;

/** What a reference matched by {@link REFERENCE} stands for, or `null` when it is not a valid one. */
function referenceValue(match: RegExpExecArray): string | null {
  const [, dec, hex, name] = match;
  if (dec !== undefined) return fromCodePoint(Number.parseInt(dec, 10));
  if (hex !== undefined) return fromCodePoint(Number.parseInt(hex, 16));
  // The pattern guarantees `name` is set when neither number form matched.
  return NAMED_ENTITIES.get(name as string) ?? null;
}

/** The first `length` code units of `units` as a string. */
function stringOf(units: Uint16Array, length: number): string {
  const pieces: string[] = [];
  for (let at = 0; at < length; at += UNITS_PER_CHUNK) {
    pieces.push(String.fromCharCode(...units.subarray(at, Math.min(length, at + UNITS_PER_CHUNK))));
  }
  return pieces.join("");
}

/**
 * Decode the five predefined XML entities and numeric character references in
 * a single pass, so `&amp;lt;` becomes `&lt;` and not `<`. Unknown or invalid
 * references are left as written.
 *
 * Decoded text goes straight into one preallocated buffer (decoding never makes text
 * longer, because a reference is at least three characters and stands for at most two
 * code units). A `replace` callback instead keeps one small string per reference alive until
 * it can join them, which for a part made of references (a 15 KB file can inflate to
 * 15.5 MiB of `&amp;`) needs about 50 times the part's size in memory.
 */
function copyChars(units: Uint16Array, length: number, text: string, range: readonly [number, number]): number {
  let len = length;
  for (let i = range[0]; i < range[1]; i++) units[len++] = text.charCodeAt(i);
  return len;
}

function decodeRefAt(text: string, at: number, units: Uint16Array, length: number): { length: number; cursor: number } {
  REFERENCE.lastIndex = at;
  const match = REFERENCE.exec(text);
  const decoded = match === null ? null : referenceValue(match);
  if (match === null || decoded === null) { units[length] = 0x26; return { length: length + 1, cursor: at + 1 }; }
  return { length: copyChars(units, length, decoded, [0, decoded.length]), cursor: at + match[0].length };
}

/** Decode XML named and numeric character references in a single linear pass. */
export function decodeEntities(text: string): string {
  let at = text.indexOf("&");
  if (at === -1) return text;
  const units = new Uint16Array(text.length);
  let length = 0;
  let cursor = 0;
  while (at !== -1) {
    length = copyChars(units, length, text, [cursor, at]);
    const next = decodeRefAt(text, at, units, length);
    length = next.length;
    cursor = next.cursor;
    at = text.indexOf("&", cursor);
  }
  return stringOf(units, copyChars(units, length, text, [cursor, text.length]));
}

/**
 * Decode `_xHHHH_` escapes, the way spreadsheet XML writes characters it cannot hold (`_x000D_` is a
 * carriage return; `_x005F_` is a literal underscore, so `_x005F_x000D_` reads as the text `_x000D_`).
 */
export function decodeEscapes(text: string): string {
  return text.replace(/_x([0-9a-fA-F]{4})_/g, (_whole: string, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)));
}

/**
 * Rebuild the text of one paragraph from its tokens, in document order.
 *
 * The pattern must be global and may define the named groups `text` (the
 * element's text, decoded here), `tab` and `br`.
 *
 * @param xml - XML for one paragraph.
 * @param tokens - A global pattern matching text, tab and line-break elements.
 */
export function tokenText(xml: string, tokens: RegExp): string {
  let out = "";
  for (const match of xml.matchAll(tokens)) {
    // The patterns passed in always declare named groups, so `groups` is set.
    const { text, tab } = match.groups as { text?: string; tab?: string };
    if (text !== undefined) out += decodeEntities(text);
    else out += tab !== undefined ? "\t" : "\n";
  }
  return out;
}

/**
 * The value of attribute `name` in a tag's attribute text (as in {@link XmlElement.attrs}),
 * or `undefined` when it is absent.
 *
 * Attributes are read left to right, so text that merely looks like an attribute
 * inside another attribute's quoted value is never mistaken for one, and `x:t` is
 * not `t`. Values are returned as written; entities are not decoded.
 */
export function attribute(attrs: string, name: string): string | undefined {
  // One attribute starts at a whitespace character (not a run of them) and each part is bounded by
  // the next quote or delimiter, so matching is linear. Values may be double-quoted, single-quoted
  // or bare. The literal is evaluated per call, which keeps `lastIndex` private, and looping with
  // `exec` is about twice as fast as `matchAll`: this runs for every worksheet cell.
  const pattern = /\s([^\s=/<>"']+)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'<>=`/]+))/g;
  for (let match = pattern.exec(attrs); match !== null; match = pattern.exec(attrs)) {
    if (match[1] === name) return match[2] ?? match[3] ?? match[4];
  }
  return undefined;
}

/** One element found by {@link elements}. */
export interface XmlElement {
  /** The whole element, from `<tag` to its end tag or `/>`. */
  outer: string;
  /** The text between the tag name and the closing `>` (attributes, possibly a trailing `/`). */
  attrs: string;
  /** The content between the start and end tags, or `undefined` for a self-closing tag. */
  inner: string | undefined;
}

/** True when `char` may follow a tag name, so `<w:p` matches `<w:p>` but not `<w:pPr>`. */
function endsTagName(char: string | undefined): boolean {
  return char === ">" || char === "/" || char === " " || char === "\t" || char === "\n" || char === "\r";
}

/** Where one element found by {@link eachElement} sits in the XML. */
interface ElementSpan {
  /** Offset of the `<` that starts the element. */
  start: number;
  /** Offset just after the tag name, where the attribute text begins. */
  attrsStart: number;
  /** Offset of the `>` that closes the start tag. */
  tagEnd: number;
  /** Offset of the end tag, or `-1` for a self-closing element. */
  closeAt: number;
  /** Offset just past the whole element. */
  end: number;
}

/**
 * Call `visit` for every `<tag ...>...</tag>` element, and every self-closing `<tag/>`, in
 * `xml`, in order. Each element ends at the first matching end tag, so nested elements
 * with the same name are not supported.
 *
 * Runs in linear time. A regular expression with a lazy `[\s\S]*?` body is
 * quadratic when an archive contains many start tags with no end tag, which a
 * small hostile file can use to block the event loop for minutes.
 */
function stepElement(
  xml: string,
  bounds: { pos: number; nameEnd: number; tagEnd: number; close: string },
  state: { closeMissing: boolean },
  visit: (span: ElementSpan) => void,
): number {
  const { pos, nameEnd, tagEnd, close } = bounds;
  if (xml[tagEnd - 1] === "/") {
    visit({ start: pos, attrsStart: nameEnd, tagEnd, closeAt: -1, end: tagEnd + 1 });
    return tagEnd + 1;
  }
  if (state.closeMissing) return tagEnd + 1;
  const closeAt = xml.indexOf(close, tagEnd + 1);
  if (closeAt === -1) { state.closeMissing = true; return tagEnd + 1; }
  visit({ start: pos, attrsStart: nameEnd, tagEnd, closeAt, end: closeAt + close.length });
  return closeAt + close.length;
}

function eachElement(xml: string, tag: string, visit: (span: ElementSpan) => void): void {
  const open = `<${tag}`;
  const close = `</${tag}>`;
  const state = { closeMissing: false };
  let pos = xml.indexOf(open);
  while (pos !== -1) {
    const nameEnd = pos + open.length;
    const tagEnd = endsTagName(xml[nameEnd]) ? xml.indexOf(">", nameEnd) : nameEnd;
    if (tagEnd === -1) break;
    const nextAt = tagEnd > nameEnd || xml[nameEnd] === ">" ? stepElement(xml, { pos, nameEnd, tagEnd, close }, state, visit) : tagEnd + 1;
    pos = xml.indexOf(open, nextAt);
  }
}

/**
 * Find every `<tag ...>...</tag>` element, and every self-closing `<tag/>`, in
 * `xml`, in order. See {@link eachElement} for how elements end and why it is linear.
 */
export function elements(xml: string, tag: string): XmlElement[] {
  const found: XmlElement[] = [];
  eachElement(xml, tag, ({ start, attrsStart, tagEnd, closeAt, end }) => {
    found.push({
      outer: xml.slice(start, end),
      attrs: xml.slice(attrsStart, tagEnd),
      inner: closeAt === -1 ? undefined : xml.slice(tagEnd + 1, closeAt),
    });
  });
  return found;
}

/**
 * `xml` without its `<!-- ... -->` comments. A comment is never content, but a text
 * pattern cannot tell `<w:t>` inside a comment from a real one. An unterminated comment
 * removes everything after it: a parser would reject such a part, and its tail is not
 * content either. Runs in linear time.
 */
export function stripComments(xml: string): string {
  let start = xml.indexOf("<!--");
  if (start === -1) return xml;
  let out = "";
  let cursor = 0;
  while (start !== -1) {
    out += xml.slice(cursor, start);
    const end = xml.indexOf("-->", start + 4);
    if (end === -1) return out;
    cursor = end + 3;
    start = xml.indexOf("<!--", cursor);
  }
  return out + xml.slice(cursor);
}

/**
 * `xml` without every `<tag ...>...</tag>` element and self-closing `<tag/>`. Elements are
 * found as {@link elements} finds them: a start tag with no end tag is left in place.
 */
export function removeElements(xml: string, tag: string): string {
  let out = "";
  let cursor = 0;
  eachElement(xml, tag, ({ start, end }) => {
    out += xml.slice(cursor, start);
    cursor = end;
  });
  return out + xml.slice(cursor);
}

/**
 * Extract every `<tag ...>...</tag>` block, and every self-closing `<tag/>`, from
 * `xml`, in order. Self-closing tags are kept so positional lists such as the
 * xlsx shared-strings table stay aligned.
 */
export function blocks(xml: string, tag: string): string[] {
  return elements(xml, tag).map((element) => element.outer);
}

/** Text of all `<t>` elements in a fragment, joined without separators. Spreadsheet strings: `_xHHHH_` escapes are decoded. */
export function joinedText(fragment: string): string {
  const texts = [...fragment.matchAll(/<t(?:\s[^<>]*)?>([^<]*)<\/t>/g)].map((m) => decodeEscapes(decodeEntities(m[1] as string)));
  return texts.join("");
}
