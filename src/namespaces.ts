/**
 * Namespace prefixes. The readers look for `w:p`, `a:t` and unprefixed spreadsheet elements, which is what Office
 * writes, but a part may bind the same namespace to another prefix (`x:c` from .NET report generators,
 * `ns0:p` from Python's ElementTree). This renames such a prefix to the usual one.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { OoxmlFormat } from "./types.js";

/** The namespace each format's text lives in (transitional and strict URIs), and the prefix the readers expect. */
interface Expected {
  uris: readonly string[];
  /** The prefix the readers use, with its colon; empty for unprefixed elements. */
  prefix: string;
}

const EXPECTED: Readonly<Record<OoxmlFormat, Expected>> = {
  docx: {
    uris: ["http://schemas.openxmlformats.org/wordprocessingml/2006/main", "http://purl.oclc.org/ooxml/wordprocessingml/main"],
    prefix: "w:",
  },
  xlsx: {
    uris: ["http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main"],
    prefix: "",
  },
  pptx: {
    uris: ["http://schemas.openxmlformats.org/drawingml/2006/main", "http://purl.oclc.org/ooxml/drawingml/main"],
    prefix: "a:",
  },
};

/** The first element's start tag (the declarations that bind prefixes are on it), or `null`. */
const ROOT_TAG = /<[A-Za-z_][^>]*>/;
const DECLARATION = /\sxmlns:([A-Za-z_][\w.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

/**
 * `xml` with the prefix its root element binds to the format's main namespace renamed to the usual one.
 * Only the root's declarations are read, and only tag names change. Parts that already use the usual
 * prefix, or the default namespace, come back untouched.
 *
 * @param xml - One part's XML.
 * @param format - The document format the part belongs to.
 */
export function withUsualPrefix(xml: string, format: OoxmlFormat): string {
  const root = ROOT_TAG.exec(xml)?.[0] ?? "";
  const { uris, prefix: usual } = EXPECTED[format];
  const bound = new Map<string, string>();
  for (const declaration of root.matchAll(DECLARATION)) bound.set(declaration[1] as string, declaration[2] ?? (declaration[3] as string));
  let found: string | null = null;
  for (const [name, uri] of bound) if (uris.includes(uri)) found = name;
  const usualName = usual.slice(0, -1);
  // Leave the part alone when it needs no change, or when the usual prefix means something else in it.
  if (found === null || found + ":" === usual || (usualName !== "" && bound.has(usualName))) return xml;
  return xml.replaceAll("<" + found + ":", "<" + usual).replaceAll("</" + found + ":", "</" + usual);
}
