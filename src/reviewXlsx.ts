/**
 * Deterministic review detectors for SpreadsheetML (.xlsx).
 *
 * Reuses already-inflated worksheet XML and workbook metadata and performs zero extra ZIP inflation.
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { ReviewCollector } from "./reviewCatalog.js";
import type { ReviewLocation } from "./reviewTypes.js";
import { CellAccumulator, collapseColIntervals, collapseNumbers, spansMultiRowAndCol, xlsxLoc } from "./reviewXlsxCells.js";
import type { WorkbookSheet } from "./workbook.js";
import { attribute } from "./xml.js";
import type { ZipEntryMeta } from "./zip.js";

/** One worksheet already inflated during extraction, kept for the review pass. */
export interface InflatedSheet {
  readonly part: string;
  readonly xml: string;
  readonly paddingCapped: boolean;
}

/** Input bundle for {@link scanXlsxReview}. */
export interface XlsxReviewInput {
  readonly entries: readonly ZipEntryMeta[];
  readonly sheets: readonly WorkbookSheet[];
  readonly inflatedSheets: readonly InflatedSheet[];
  readonly collector: ReviewCollector;
  readonly maxSamples: number;
}

interface SheetContext {
  readonly part: string;
  readonly sheet: string | undefined;
  readonly collector: ReviewCollector;
}

interface CellBuckets {
  readonly missingCache: CellAccumulator;
  readonly errorCells: CellAccumulator;
  readonly externalRefs: CellAccumulator;
}

const FORMULA_ERRORS = new Set([
  "#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A",
  "#NUM!", "#NULL!", "#GETTING_DATA", "#SPILL!", "#CALC!",
]);

const EXTERNAL_LINK_PART = /^xl\/externalLinks\/.+/;
const CHART_OR_DRAWING_PART = /^xl\/(?:charts|drawings)\/.+/;
const UNREAD_SHEET_KIND = /^xl\/(?:chartsheets|macrosheets|dialogsheets)\/.+/;
const COMMENTS_PART = /^xl\/(?:comments\d*\.xml|threadedComments\/.+)/;
const EXTERNAL_FORMULA = /\[\d+\]/;

function isTrueAttr(value: string | undefined): boolean {
  return value === "1" || value?.toLowerCase() === "true";
}

function scanHiddenRows(xml: string, ctx: SheetContext): void {
  const rows: number[] = [];
  let seq = 0;
  for (const match of xml.matchAll(/<row(\s[^<>]*)?\/?>/g)) {
    const attrs = match[1] ?? "";
    const written = attribute(attrs, "r");
    const num = written !== undefined && /^\d+$/.test(written) ? Number(written) : seq + 1;
    seq = num;
    if (isTrueAttr(attribute(attrs, "hidden"))) rows.push(num);
  }
  const collapsed = collapseNumbers(rows);
  if (collapsed.length === 0) return;
  const samples = collapsed.map((r) => ({ ...xlsxLoc(ctx.part, ctx.sheet), rows: r }));
  ctx.collector.add("hidden_rows", ctx.part, samples[0] as ReviewLocation, { count: rows.length, samples });
}

function parseHiddenColInterval(attrs: string): [number, number] | null {
  if (!isTrueAttr(attribute(attrs, "hidden"))) return null;
  const min = Number(attribute(attrs, "min"));
  const max = Number(attribute(attrs, "max") ?? min);
  return Number.isInteger(min) && Number.isInteger(max) && min >= 1 && max >= min ? [min, max] : null;
}

function scanHiddenCols(xml: string, ctx: SheetContext): void {
  const intervals: [number, number][] = [];
  for (const match of xml.matchAll(/<col(\s[^<>]+)\/?>/g)) {
    const interval = parseHiddenColInterval(match[1] as string);
    if (interval !== null) intervals.push(interval);
  }
  const collapsed = collapseColIntervals(intervals);
  if (collapsed.length === 0) return;
  const samples = collapsed.map((c) => ({ ...xlsxLoc(ctx.part, ctx.sheet), columns: c }));
  ctx.collector.add("hidden_columns", ctx.part, samples[0] as ReviewLocation, { count: intervals.length, samples });
}

function scanMergedCells(xml: string, ctx: SheetContext): void {
  if (!xml.includes("<mergeCell")) return;
  for (const match of xml.matchAll(/<mergeCell(\s[^<>]+)\/?>/g)) {
    const ref = attribute(match[1] as string, "ref");
    if (ref === undefined || ref === "") continue;
    ctx.collector.add("merged_cells", ctx.part, { ...xlsxLoc(ctx.part, ctx.sheet), range: ref }, { severity: spansMultiRowAndCol(ref) ? "warn" : "info" });
  }
}

function flushAccumulator(
  acc: CellAccumulator,
  code: "formula_no_cached_value" | "formula_error_value" | "external_workbook_link",
  ctx: SheetContext,
): void {
  if (acc.count === 0) return;
  const samples = acc.toLocations(ctx.part, ctx.sheet);
  ctx.collector.add(code, ctx.part, samples[0] as ReviewLocation, { count: acc.count, samples });
}

function inspectFormulaDetails(inner: string, ref: string | undefined, value: string | undefined, buckets: CellBuckets): void {
  if (value === undefined || value === "") buckets.missingCache.push(ref);
  const formula = /<f(?:\s[^<>]*)?>([^<]*)<\/f>/.exec(inner)?.[1];
  if (formula !== undefined && EXTERNAL_FORMULA.test(formula)) buckets.externalRefs.push(ref);
}

function inspectOneCell(attrs: string, inner: string, buckets: CellBuckets): void {
  const hasFormula = /<f(?=[\s/>])/.test(inner);
  if (!hasFormula && attribute(attrs, "t") !== "e") return;
  const ref = attribute(attrs, "r");
  const value = /<v(?:\s[^<>]*)?>([^<]*)<\/v>/.exec(inner)?.[1];
  if (value !== undefined && FORMULA_ERRORS.has(value)) buckets.errorCells.push(ref);
  if (hasFormula) inspectFormulaDetails(inner, ref, value, buckets);
}

function nextErrorAttr(xml: string, from: number): number {
  const dbl = xml.indexOf('t="e"', from);
  const sgl = xml.indexOf("t='e'", from);
  if (dbl === -1) return sgl;
  if (sgl === -1) return dbl;
  return dbl < sgl ? dbl : sgl;
}

function advanceF(xml: string, pos: number, minPos: number): number {
  let cur = pos;
  while (cur !== -1 && cur < minPos) cur = xml.indexOf("<f", cur + 2);
  return cur;
}

function advanceE(xml: string, pos: number, minPos: number): number {
  let cur = pos;
  while (cur !== -1 && cur < minPos) cur = nextErrorAttr(xml, cur + 5);
  return cur;
}

function inRange(pos: number, limit: number): boolean {
  return pos !== -1 && pos < limit;
}

function endsTagName(char: string | undefined): boolean {
  return char === ">" || char === "/" || char === " " || char === "\t" || char === "\n" || char === "\r";
}

interface CellSpan {
  readonly nameEnd: number;
  readonly tagEnd: number;
  readonly closeAt: number;
}

function matchCellSpanAt(xml: string, pos: number): CellSpan | "skip" | "eof" {
  const nameEnd = pos + 2;
  if (!endsTagName(xml[nameEnd])) return "skip";
  const tagEnd = xml.indexOf(">", nameEnd);
  if (tagEnd === -1) return "eof";
  if (xml[tagEnd - 1] === "/") return "skip";
  const closeAt = xml.indexOf("</c>", tagEnd + 1);
  return closeAt === -1 ? "eof" : { nameEnd, tagEnd, closeAt };
}

function nextCellSpan(xml: string, from: number): CellSpan | null {
  let pos = xml.indexOf("<c", from);
  while (pos !== -1) {
    const res = matchCellSpanAt(xml, pos);
    if (res === "eof") return null;
    if (res !== "skip") return res;
    pos = xml.indexOf("<c", pos + 2);
  }
  return null;
}

function scanCells(xml: string, ctx: SheetContext, maxSamples: number): void {
  let nextF = xml.indexOf("<f");
  let nextE = nextErrorAttr(xml, 0);
  if (nextF === -1 && nextE === -1) return;
  const buckets: CellBuckets = {
    missingCache: new CellAccumulator(maxSamples),
    errorCells: new CellAccumulator(maxSamples),
    externalRefs: new CellAccumulator(maxSamples),
  };
  let span = nextCellSpan(xml, 0);
  while (span !== null && (nextF !== -1 || nextE !== -1)) {
    nextF = advanceF(xml, nextF, span.tagEnd);
    nextE = advanceE(xml, nextE, span.nameEnd);
    if (inRange(nextF, span.closeAt) || inRange(nextE, span.tagEnd)) {
      inspectOneCell(xml.slice(span.nameEnd, span.tagEnd), xml.slice(span.tagEnd + 1, span.closeAt), buckets);
    }
    span = nextCellSpan(xml, span.closeAt + 4);
  }
  flushAccumulator(buckets.missingCache, "formula_no_cached_value", ctx);
  flushAccumulator(buckets.errorCells, "formula_error_value", ctx);
  flushAccumulator(buckets.externalRefs, "external_workbook_link", ctx);
}

function scanXlsxDirectory(entries: readonly ZipEntryMeta[], collector: ReviewCollector): void {
  for (const entry of entries) {
    if (EXTERNAL_LINK_PART.test(entry.name)) collector.add("external_workbook_link", "package", { format: "xlsx", part: entry.name });
    else if (CHART_OR_DRAWING_PART.test(entry.name)) collector.add("chart_or_drawing", "package", { format: "xlsx", part: entry.name });
    else if (UNREAD_SHEET_KIND.test(entry.name)) collector.add("unread_sheet_kind", "package", { format: "xlsx", part: entry.name });
    else if (COMMENTS_PART.test(entry.name)) collector.add("comments_present", "package", { format: "xlsx", part: entry.name });
  }
}

function indexWorkbookSheets(sheets: readonly WorkbookSheet[], collector: ReviewCollector): Map<string, string> {
  const nameByPart = new Map<string, string>();
  for (const sheet of sheets) {
    nameByPart.set(sheet.part, sheet.name);
    if (sheet.state === "hidden") collector.add("hidden_sheet", sheet.part, { format: "xlsx", part: sheet.part, sheet: sheet.name });
    else if (sheet.state === "veryHidden") collector.add("very_hidden_sheet", sheet.part, { format: "xlsx", part: sheet.part, sheet: sheet.name });
  }
  return nameByPart;
}

function scanOneSheet(item: InflatedSheet, sheet: string | undefined, hasWorkbook: boolean, ctx: { collector: ReviewCollector; maxSamples: number }): void {
  if (hasWorkbook && sheet === undefined) ctx.collector.add("unlisted_sheet", item.part, { format: "xlsx", part: item.part });
  if (item.paddingCapped) ctx.collector.add("sheet_text_padding_capped", item.part, xlsxLoc(item.part, sheet));
  const sheetCtx: SheetContext = { part: item.part, sheet, collector: ctx.collector };
  if (item.xml.includes("hidden=")) {
    scanHiddenRows(item.xml, sheetCtx);
    scanHiddenCols(item.xml, sheetCtx);
  }
  scanMergedCells(item.xml, sheetCtx);
  scanCells(item.xml, sheetCtx, ctx.maxSamples);
}

/** Run all xlsx review detectors. */
export function scanXlsxReview(input: XlsxReviewInput): void {
  const nameByPart = indexWorkbookSheets(input.sheets, input.collector);
  for (const item of input.inflatedSheets) {
    scanOneSheet(item, nameByPart.get(item.part), input.sheets.length > 0, {
      collector: input.collector,
      maxSamples: input.maxSamples,
    });
  }
  scanXlsxDirectory(input.entries, input.collector);
}
