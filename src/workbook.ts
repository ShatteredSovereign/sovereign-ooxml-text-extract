/**
 * Workbook sheet order and sheet metadata. A spreadsheet's sheets are shown in the order of the
 * `<sheet>` entries in `xl/workbook.xml`, which need not match the numbers in their part names
 * (`sheet1.xml` can be the third tab). Each entry names its part through a relationship id, resolved
 * in `xl/_rels/workbook.xml.rels`.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import { decodeXml } from "./encoding.js";
import { attribute, decodeEntities, stripComments } from "./xml.js";
import { readEntry } from "./zip.js";
import type { ZipEntryMeta } from "./zip.js";

/** One worksheet listed in `xl/workbook.xml`, resolved to its archive part. */
export interface WorkbookSheet {
  /** Resolved archive part path such as `xl/worksheets/sheet1.xml`. */
  readonly part: string;
  /** Sheet display name from the `name` attribute, or empty string when absent. */
  readonly name: string;
  /** Visibility state when the sheet is hidden or veryHidden. */
  readonly state?: "hidden" | "veryHidden";
}

const WORKBOOK = "xl/workbook.xml";
const WORKBOOK_RELS = "xl/_rels/workbook.xml.rels";
// The workbook and its relationships are metadata, not text, so they get their own small budget instead
// of drawing on maxXmlBytes: a large workbook part can never starve the sheets of budget.
const MAX_METADATA_BYTES = 4 * 1024 * 1024;
const RELATIONSHIPS_NS = [
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  "http://purl.oclc.org/ooxml/officeDocument/relationships",
];
const DECLARATION = /\sxmlns:([^\s=/<>"']+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
// One element start tag. Names and attribute runs exclude "<", so a failed match stops at the next tag
// and the scan stays linear on a part made of unterminated tags.
const START_TAG = /<([^\s/<>]+)([^<>]*)>/g;

/** Read and decode a metadata part, or `null` when it is missing, unreadable or too large. */
function readMetadata(zip: Buffer, entries: readonly ZipEntryMeta[], name: string): string | null {
  // As elsewhere, the first copy of a part is the one read.
  const entry = entries.find((candidate) => candidate.name === name);
  if (entry === undefined) return null;
  const result = readEntry(zip, entry, MAX_METADATA_BYTES);
  if ("skipped" in result) return null;
  const decoded = decodeXml(result.data);
  return decoded === null ? null : stripComments(decoded);
}

/** The prefixes (without colon) bound to the relationships namespace anywhere in `xml`. */
function relationshipPrefixes(xml: string): Set<string> {
  const prefixes = new Set<string>();
  for (const match of xml.matchAll(DECLARATION)) {
    if (RELATIONSHIPS_NS.includes(match[2] ?? (match[3] as string))) prefixes.add(match[1] as string);
  }
  return prefixes;
}

/** The relationship id of a `<sheet>` element: the `id` attribute in the relationships namespace. */
function sheetRelationshipId(attrs: string, prefixes: ReadonlySet<string>): string | undefined {
  for (const prefix of prefixes) {
    const id = attribute(attrs, prefix + ":id");
    if (id !== undefined) return decodeEntities(id);
  }
  const conventional = attribute(attrs, "r:id");
  return conventional === undefined ? undefined : decodeEntities(conventional);
}

/** Local name of a possibly prefixed tag name. */
function localName(tag: string): string {
  return tag.slice(tag.indexOf(":") + 1);
}

interface RawSheetEntry {
  readonly id: string;
  readonly name: string;
  readonly state?: "hidden" | "veryHidden";
}

/** Raw `<sheet>` entries from `xl/workbook.xml`, in workbook order. */
function parseSheetEntry(attrs: string, prefixes: ReadonlySet<string>): RawSheetEntry | undefined {
  const id = sheetRelationshipId(attrs, prefixes);
  if (id === undefined) return undefined;
  const rawName = attribute(attrs, "name");
  const name = rawName === undefined ? "" : decodeEntities(rawName);
  const rawState = attribute(attrs, "state");
  const state = rawState === "hidden" || rawState === "veryHidden" ? rawState : undefined;
  return state === undefined ? { id, name } : { id, name, state };
}

function rawSheetEntries(workbook: string): RawSheetEntry[] {
  const prefixes = relationshipPrefixes(workbook);
  const items: RawSheetEntry[] = [];
  for (const match of workbook.matchAll(START_TAG)) {
    if (localName(match[1] as string) !== "sheet") continue;
    const entry = parseSheetEntry(match[2] as string, prefixes);
    if (entry !== undefined) items.push(entry);
  }
  return items;
}

/**
 * Resolve a relationship `Target` of the workbook part to an archive entry name, or `null` when it
 * leaves the package or is not a plain path. A target starting with `/` is from the package root;
 * otherwise it is relative to `xl/`. Some writers also put the `xl/` prefix on a relative target.
 */
function safeDecodeUri(target: string): string {
  try {
    return decodeURIComponent(target);
  } catch {
    return target; // Not valid percent-encoding: use the target as written.
  }
}

function applyPathSegment(segments: string[], segment: string): boolean {
  if (segment === "" || segment === ".") return true;
  if (segment !== "..") { segments.push(segment); return true; }
  if (segments.length === 0) return false;
  segments.pop();
  return true;
}

/** Resolve a workbook relationship Target to an archive-relative path, or `null` if invalid. */
export function resolveWorkbookTarget(target: string): string | null {
  const path = safeDecodeUri(target).replaceAll("\\", "/");
  const segments = path.startsWith("/") || path.startsWith("xl/") ? [] : ["xl"];
  for (const segment of path.split("/")) {
    if (!applyPathSegment(segments, segment)) return null;
  }
  return segments.length === 0 ? null : segments.join("/");
}

/** Map each relationship id to its internal target. The first relationship with an id wins. */
function parseInternalRelationship(attrs: string): readonly [string, string] | undefined {
  const written = attribute(attrs, "Id");
  const target = attribute(attrs, "Target");
  if (written === undefined || target === undefined) return undefined;
  if ((attribute(attrs, "TargetMode") ?? "").trim().toLowerCase() === "external") return undefined;
  const resolved = resolveWorkbookTarget(decodeEntities(target));
  return resolved === null ? undefined : [decodeEntities(written), resolved];
}

function relationshipTargets(rels: string): Map<string, string> {
  const targets = new Map<string, string>();
  for (const match of rels.matchAll(START_TAG)) {
    if (localName(match[1] as string) !== "Relationship") continue;
    const pair = parseInternalRelationship(match[2] as string);
    if (pair !== undefined && !targets.has(pair[0])) targets.set(pair[0], pair[1]);
  }
  return targets;
}

/**
 * Worksheets listed in `xl/workbook.xml` in workbook order, with resolved part path, display name
 * and visibility state. Returns an empty list when the workbook or its relationships are missing or unusable.
 *
 * @param zip - The whole archive.
 * @param entries - The archive's entries, as listed by the ZIP reader.
 */
export function workbookSheets(zip: Buffer, entries: readonly ZipEntryMeta[]): WorkbookSheet[] {
  const workbook = readMetadata(zip, entries, WORKBOOK);
  const rels = readMetadata(zip, entries, WORKBOOK_RELS);
  if (workbook === null || rels === null) return [];
  const targets = relationshipTargets(rels);
  const sheets: WorkbookSheet[] = [];
  const seen = new Set<string>();
  for (const entry of rawSheetEntries(workbook)) {
    const target = targets.get(entry.id);
    if (target === undefined || seen.has(target)) continue;
    seen.add(target);
    sheets.push(
      entry.state === undefined
        ? { part: target, name: entry.name }
        : { part: target, name: entry.name, state: entry.state },
    );
  }
  return sheets;
}

