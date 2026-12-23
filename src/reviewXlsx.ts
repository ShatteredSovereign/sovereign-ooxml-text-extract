/**
 * Deterministic review detectors for SpreadsheetML (.xlsx).
 *
 * Reuses already-inflated worksheet XML and workbook metadata — performs zero extra ZIP inflation.
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { ReviewCollector } from "./reviewCatalog.js";
import type { ReviewLocation } from "./reviewTypes.js";
import type { WorkbookSheet } from "./workbook.js";
import { attribute } from "./xml.js";
import type { ZipEntryMeta } from "./zip.js";

/** One worksheet already inflated during extraction, kept for the review pass. */
export interface InflatedSheet {
  readonly part: string;
  readonly xml: string;
  readonly paddingCapped: boolean;
}

const FORMULA_ERRORS = new Set([
  "#REF!",
  "#VALUE!",
  "#NAME?",
  "#DIV/0!",
  "#N/A",
  "#NUM!",
  "#NULL!",
  "#GETTING_DATA",
  "#SPILL!",
  "#CALC!",
]);

const EXTERNAL_LINK_PART = /^xl\/externalLinks\/.+/;
const CHART_OR_DRAWING_PART = /^xl\/(?:charts|drawings)\/.+/;
const UNREAD_SHEET_KIND = /^xl\/(?:chartsheets|macrosheets|dialogsheets)\/.+/;
const COMMENTS_PART = /^xl\/(?:comments\d*\.xml|threadedComments\/.+)/;
const EXTERNAL_FORMULA = /\[\d+\]/;

/** Convert a 1-based column number (1 = A, 27 = AA) to Excel column letters. */
function colLetters(index: number): string {
  let n = index;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/** Parse a cell reference like D2 into 1-based column and row numbers, or null. */
function parseCellRef(ref: string): { col: number; row: number } | null {
  const match = /^([A-Za-z]{1,3})(\d+)$/.exec(ref);
  if (match === null) return null;
  let col = 0;
  for (const ch of (match[1] as string).toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  const row = Number(match[2]);
  return row >= 1 ? { col, row } : null;
}

/** True when a merge range like A1:B2 spans more than one row AND more than one column. */
function spansMultiRowAndCol(ref: string): boolean {
  const colon = ref.indexOf(":");
  if (colon === -1) return false;
  const a = parseCellRef(ref.slice(0, colon));
  const b = parseCellRef(ref.slice(colon + 1));
  return a !== null && b !== null && a.col !== b.col && a.row !== b.row;
}

/** Collapse sorted positive numbers into contiguous ranges like "5" or "5:9". */
function collapseNumbers(nums: readonly number[]): string[] {
  if (nums.length === 0) return [];
  const sorted = [...new Set(nums)].sort((a, b) => a - b);
  const ranges: string[] = [];
  let start = sorted[0] as number;
  let end = start;
  for (let i = 1; i < sorted.length; i++) {
    const n = sorted[i] as number;
    if (n === end + 1) {
      end = n;
    } else {
      ranges.push(start === end ? String(start) : String(start) + ":" + String(end));
      start = n;
      end = n;
    }
  }
  ranges.push(start === end ? String(start) : String(start) + ":" + String(end));
  return ranges;
}

/** Collapse [min, max] 1-based column intervals into formatted letter ranges like "C:D". */
function collapseColIntervals(intervals: readonly [number, number][]): string[] {
  if (intervals.length === 0) return [];
  const sorted = [...intervals].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const merged: [number, number][] = [];
  let [start, end] = sorted[0] as [number, number];
  for (let i = 1; i < sorted.length; i++) {
    const [a, b] = sorted[i] as [number, number];
    if (a <= end + 1) {
      if (b > end) end = b;
    } else {
      merged.push([start, end]);
      start = a;
      end = b;
    }
  }
  merged.push([start, end]);
  return merged.map(([a, b]) => (a === b ? colLetters(a) : colLetters(a) + ":" + colLetters(b)));
}

interface CellRun {
  startRef: string;
  endRef: string;
  endCol: number;
  endRow: number;
  dir: "none" | "col" | "row";
}

/** Bounded streaming accumulator that collapses contiguous cell refs into ranges while tracking exact count. */
class CellAccumulator {
  public count = 0;
  private readonly runs: CellRun[] = [];
  private readonly maxSamples: number;

  public constructor(maxSamples: number) {
    this.maxSamples = maxSamples;
  }

  /** Record one cell reference (or undefined if the cell had no r attribute). */
  public push(ref: string | undefined): void {
    this.count += 1;
    if (ref === undefined || this.maxSamples === 0) return;
    const parsed = parseCellRef(ref);
    const last = this.runs[this.runs.length - 1];
    if (parsed !== null && last !== undefined && this.tryExtend(last, parsed, ref)) return;
    if (this.runs.length >= this.maxSamples) return;
    this.runs.push({
      startRef: ref,
      endRef: ref,
      endCol: parsed?.col ?? -1,
      endRow: parsed?.row ?? -1,
      dir: "none",
    });
  }

  /** Convert accumulated runs into xlsx ReviewLocation samples. */
  public toLocations(part: string, sheet: string | undefined): ReviewLocation[] {
    if (this.runs.length === 0) return [xlsxLoc(part, sheet)];
    return this.runs.map((run) => {
      const base = xlsxLoc(part, sheet);
      return run.startRef === run.endRef
        ? { ...base, cell: run.startRef }
        : { ...base, range: run.startRef + ":" + run.endRef };
    });
  }

  private tryExtend(last: CellRun, parsed: { col: number; row: number }, ref: string): boolean {
    if (last.endCol < 0) return false;
    if ((last.dir === "none" || last.dir === "col") && parsed.col === last.endCol && parsed.row === last.endRow + 1) {
      last.endRow = parsed.row;
      last.endRef = ref;
      last.dir = "col";
      return true;
    }
    if ((last.dir === "none" || last.dir === "row") && parsed.row === last.endRow && parsed.col === last.endCol + 1) {
      last.endCol = parsed.col;
      last.endRef = ref;
      last.dir = "row";
      return true;
    }
    return false;
  }
}

/** Build a base xlsx location, omitting sheet when unknown. */
function xlsxLoc(part: string, sheet: string | undefined): { format: "xlsx"; part: string; sheet?: string } {
  return sheet === undefined ? { format: "xlsx", part } : { format: "xlsx", part, sheet };
}

/** True when an XML boolean attribute value means true ("1" or "true"). */
function isTrueAttr(value: string | undefined): boolean {
  return value === "1" || value?.toLowerCase() === "true";
}

/** Scan hidden rows on one worksheet. */
function scanHiddenRows(xml: string, part: string, sheet: string | undefined, collector: ReviewCollector): void {
  const rows: number[] = [];
  let seq = 0;
  for (const match of xml.matchAll(/<row(\s[^<>]*)?\/?>/g)) {
    const attrs = match[1] ?? "";
    const written = attribute(attrs, "r");
    const num = written !== undefined && /^\d+$/.test(written) ? Number(written) : seq + 1;
    seq = num;
    if (isTrueAttr(attribute(attrs, "hidden"))) rows.push(num);
  }
  const collapsedRows = collapseNumbers(rows);
  if (collapsedRows.length > 0) {
    const samples = collapsedRows.map((r) => ({ ...xlsxLoc(part, sheet), rows: r }));
    collector.add("hidden_rows", part, samples[0] as ReviewLocation, { count: rows.length, samples });
  }
}

/** Scan hidden columns on one worksheet. */
function scanHiddenCols(xml: string, part: string, sheet: string | undefined, collector: ReviewCollector): void {
  const colIntervals: [number, number][] = [];
  for (const match of xml.matchAll(/<col(\s[^<>]+)\/?>/g)) {
    const attrs = match[1] as string;
    if (!isTrueAttr(attribute(attrs, "hidden"))) continue;
    const min = Number(attribute(attrs, "min"));
    const max = Number(attribute(attrs, "max") ?? min);
    if (Number.isInteger(min) && Number.isInteger(max) && min >= 1 && max >= min) {
      colIntervals.push([min, max]);
    }
  }
  const collapsedCols = collapseColIntervals(colIntervals);
  if (collapsedCols.length > 0) {
    const samples = collapsedCols.map((c) => ({ ...xlsxLoc(part, sheet), columns: c }));
    collector.add("hidden_columns", part, samples[0] as ReviewLocation, { count: colIntervals.length, samples });
  }
}

/** Scan <mergeCell> elements on one worksheet. */
function scanMergedCells(
  xml: string,
  part: string,
  sheet: string | undefined,
  collector: ReviewCollector,
): void {
  if (!xml.includes("<mergeCell")) return;
  for (const match of xml.matchAll(/<mergeCell(\s[^<>]+)\/?>/g)) {
    const ref = attribute(match[1] as string, "ref");
    if (ref === undefined || ref === "") continue;
    collector.add(
      "merged_cells",
      part,
      { ...xlsxLoc(part, sheet), range: ref },
      { severity: spansMultiRowAndCol(ref) ? "warn" : "info" },
    );
  }
}

/** Flush one cell accumulator into the collector if any cells matched. */
function flushAccumulator(
  acc: CellAccumulator,
  code: "formula_no_cached_value" | "formula_error_value" | "external_workbook_link",
  part: string,
  sheet: string | undefined,
  collector: ReviewCollector,
): void {
  if (acc.count === 0) return;
  const samples = acc.toLocations(part, sheet);
  collector.add(code, part, samples[0] as ReviewLocation, { count: acc.count, samples });
}

/** Classify one worksheet cell for formula cache, error value and external workbook link flags. */
function inspectOneCell(
  attrs: string,
  inner: string,
  missingCache: CellAccumulator,
  errorCells: CellAccumulator,
  externalRefs: CellAccumulator,
): void {
  const hasFormula = /<f(?=[\s/>])/.test(inner);
  const type = attribute(attrs, "t");
  if (!hasFormula && type !== "e") return;
  const ref = attribute(attrs, "r");
  const value = /<v(?:\s[^<>]*)?>([^<]*)<\/v>/.exec(inner)?.[1];
  if (value !== undefined && FORMULA_ERRORS.has(value)) errorCells.push(ref);
  if (!hasFormula) return;
  if (value === undefined || value === "") missingCache.push(ref);
  const formula = /<f(?:\s[^<>]*)?>([^<]*)<\/f>/.exec(inner)?.[1];
  if (formula !== undefined && EXTERNAL_FORMULA.test(formula)) externalRefs.push(ref);
}

/** Next occurrence of `t="e"` or `t='e'` at or after `from`, or `-1`. */
function nextErrorAttr(xml: string, from: number): number {
  const dbl = xml.indexOf('t="e"', from);
  const sgl = xml.indexOf("t='e'", from);
  if (dbl === -1) return sgl;
  if (sgl === -1) return dbl;
  return dbl < sgl ? dbl : sgl;
}

/** Advance formula-tag cursor to at least `minPos`. */
function advanceF(xml: string, pos: number, minPos: number): number {
  let cur = pos;
  while (cur !== -1 && cur < minPos) cur = xml.indexOf("<f", cur + 2);
  return cur;
}

/** Advance error-type-attribute cursor to at least `minPos`. */
function advanceE(xml: string, pos: number, minPos: number): number {
  let cur = pos;
  while (cur !== -1 && cur < minPos) cur = nextErrorAttr(xml, cur + 5);
  return cur;
}

/** True when `pos` is found and strictly before `limit`. */
function inRange(pos: number, limit: number): boolean {
  return pos !== -1 && pos < limit;
}

/** True when char may follow a tag name. */
function endsTagName(char: string | undefined): boolean {
  return char === ">" || char === "/" || char === " " || char === "\t" || char === "\n" || char === "\r";
}

interface CellSpan {
  readonly nameEnd: number;
  readonly tagEnd: number;
  readonly closeAt: number;
}

/** Find the next non-self-closing `<c>...</c>` span at or after `from`, or `null`. */
function nextCellSpan(xml: string, from: number): CellSpan | null {
  let pos = xml.indexOf("<c", from);
  while (pos !== -1) {
    const nameEnd = pos + 2;
    if (!endsTagName(xml[nameEnd])) {
      pos = xml.indexOf("<c", nameEnd);
      continue;
    }
    const tagEnd = xml.indexOf(">", nameEnd);
    if (tagEnd === -1) return null;
    if (xml[tagEnd - 1] === "/") {
      pos = xml.indexOf("<c", tagEnd + 1);
      continue;
    }
    const closeAt = xml.indexOf("</c>", tagEnd + 1);
    return closeAt === -1 ? null : { nameEnd, tagEnd, closeAt };
  }
  return null;
}

/**
 * Scan formula cells and error values on one worksheet in a single linear pass.
 * Avoids allocating cell objects for ordinary data cells so large sheets stay fast.
 */
function scanCells(
  xml: string,
  part: string,
  sheet: string | undefined,
  collector: ReviewCollector,
  maxSamples: number,
): void {
  let nextF = xml.indexOf("<f");
  let nextE = nextErrorAttr(xml, 0);
  if (nextF === -1 && nextE === -1) return;
  const missingCache = new CellAccumulator(maxSamples);
  const errorCells = new CellAccumulator(maxSamples);
  const externalRefs = new CellAccumulator(maxSamples);
  let span = nextCellSpan(xml, 0);
  while (span !== null && (nextF !== -1 || nextE !== -1)) {
    nextF = advanceF(xml, nextF, span.tagEnd);
    nextE = advanceE(xml, nextE, span.nameEnd);
    if (inRange(nextF, span.closeAt) || inRange(nextE, span.tagEnd)) {
      inspectOneCell(
        xml.slice(span.nameEnd, span.tagEnd),
        xml.slice(span.tagEnd + 1, span.closeAt),
        missingCache,
        errorCells,
        externalRefs,
      );
    }
    span = nextCellSpan(xml, span.closeAt + 4);
  }
  flushAccumulator(missingCache, "formula_no_cached_value", part, sheet, collector);
  flushAccumulator(errorCells, "formula_error_value", part, sheet, collector);
  flushAccumulator(externalRefs, "external_workbook_link", part, sheet, collector);
}

/** Scan ZIP directory entries for xlsx-specific unread or external parts. */
function scanXlsxDirectory(entries: readonly ZipEntryMeta[], collector: ReviewCollector): void {
  for (const entry of entries) {
    if (EXTERNAL_LINK_PART.test(entry.name)) {
      collector.add("external_workbook_link", "package", { format: "xlsx", part: entry.name });
    } else if (CHART_OR_DRAWING_PART.test(entry.name)) {
      collector.add("chart_or_drawing", "package", { format: "xlsx", part: entry.name });
    } else if (UNREAD_SHEET_KIND.test(entry.name)) {
      collector.add("unread_sheet_kind", "package", { format: "xlsx", part: entry.name });
    } else if (COMMENTS_PART.test(entry.name)) {
      collector.add("comments_present", "package", { format: "xlsx", part: entry.name });
    }
  }
}

/** Run all xlsx review detectors. */
export function scanXlsxReview(
  entries: readonly ZipEntryMeta[],
  sheets: readonly WorkbookSheet[],
  inflatedSheets: readonly InflatedSheet[],
  collector: ReviewCollector,
  maxSamples: number,
): void {
  const nameByPart = new Map<string, string>();
  for (const sheet of sheets) {
    nameByPart.set(sheet.part, sheet.name);
    if (sheet.state === "hidden") {
      collector.add("hidden_sheet", sheet.part, { format: "xlsx", part: sheet.part, sheet: sheet.name });
    } else if (sheet.state === "veryHidden") {
      collector.add("very_hidden_sheet", sheet.part, { format: "xlsx", part: sheet.part, sheet: sheet.name });
    }
  }

  for (const item of inflatedSheets) {
    const sheet = nameByPart.get(item.part);
    if (sheets.length > 0 && sheet === undefined) {
      collector.add("unlisted_sheet", item.part, { format: "xlsx", part: item.part });
    }
    if (item.paddingCapped) {
      collector.add("sheet_text_padding_capped", item.part, xlsxLoc(item.part, sheet));
    }
    if (item.xml.includes("hidden=")) {
      scanHiddenRows(item.xml, item.part, sheet, collector);
      scanHiddenCols(item.xml, item.part, sheet, collector);    }
    scanMergedCells(item.xml, item.part, sheet, collector);
    scanCells(item.xml, item.part, sheet, collector, maxSamples);
  }

  scanXlsxDirectory(entries, collector);
}
