/**
 * Deterministic review detectors for PresentationML (.pptx).
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { ReviewXmlReader } from "./reviewBudget.js";
import type { ReviewCollector } from "./reviewCatalog.js";
import { attribute, decodeEntities, elements } from "./xml.js";
import type { ZipEntryMeta } from "./zip.js";

/** One slide already inflated during extraction, kept for the review pass. */
export interface InflatedSlide {
  readonly part: string;
  readonly slide: number;
  readonly xml: string;
}

/** Input bundle for {@link scanPptxReview}. */
export interface PptxReviewInput {
  readonly zip: Buffer;
  readonly entries: readonly ZipEntryMeta[];
  readonly slides: readonly InflatedSlide[];
  readonly collector: ReviewCollector;
  readonly reader: ReviewXmlReader;
}

const PRESENTATION = "ppt/presentation.xml";
const PRESENTATION_RELS = "ppt/_rels/presentation.xml.rels";
const COMMENTS_PART = /^ppt\/comments\/.+/;
const HAS_SLIDE_TEXT = /<a:t(?:\s[^<>]*)?>[^<]+<\/a:t>/;
const HIDDEN_SLIDE = /<p:sld\b[^<>]*\bshow\s*=\s*(?:"(?:0|false)"|'(?:0|false)'|(?:0|false)(?=[\s/>]))/i;
const CHART_OR_DIAGRAM_REF = /\/(?:chart|diagram)\b|<(?:c:chart|dgm:relIds)(?=[\s/>])/;
const START_TAG = /<([^\s/<>]+)([^<>]*)>/g;

function countMatches(text: string, pattern: RegExp): number {
  return text.match(pattern)?.length ?? 0;
}

function slideNumberFromTarget(target: string): number | null {
  const clean = target.replace(/\\/g, "/").replace(/^\/+/, "");
  const normalized = clean.startsWith("ppt/") ? clean : "ppt/" + clean;
  const match = /^ppt\/slides\/slide(\d+)\.xml$/.exec(normalized);
  return match === null ? null : Number(match[1]);
}

function slideTargets(relsXml: string): Map<string, number> {
  const targets = new Map<string, number>();
  for (const match of relsXml.matchAll(START_TAG)) {
    const tag = match[1] as string;
    if (tag.slice(tag.indexOf(":") + 1) !== "Relationship") continue;
    const attrs = match[2] as string;
    const id = attribute(attrs, "Id");
    const target = attribute(attrs, "Target");
    if (id === undefined || target === undefined || targets.has(id)) continue;
    const num = slideNumberFromTarget(decodeEntities(target));
    if (num !== null) targets.set(decodeEntities(id), num);
  }
  return targets;
}

function extractSlideOrder(presXml: string, targets: Map<string, number>): number[] {
  const order: number[] = [];
  for (const match of presXml.matchAll(/<p:sldId(\s[^<>]*)?\/?>/g)) {
    const id = attribute(match[1] ?? "", "r:id");
    if (id === undefined) continue;
    const slide = targets.get(decodeEntities(id));
    if (slide !== undefined) order.push(slide);
  }
  return order;
}

function isOutOfOrder(order: readonly number[]): boolean {
  for (let i = 1; i < order.length; i++) {
    if ((order[i] as number) < (order[i - 1] as number)) return true;
  }
  return false;
}

function checkSlideOrder(zip: Buffer, entries: readonly ZipEntryMeta[], collector: ReviewCollector, reader: ReviewXmlReader): void {
  const presEntry = entries.find((e) => e.name === PRESENTATION);
  const relsEntry = entries.find((e) => e.name === PRESENTATION_RELS);
  if (presEntry === undefined || relsEntry === undefined) return;
  const presXml = reader.readXml(zip, presEntry, "pptx");
  const relsXml = presXml === null ? null : reader.readXml(zip, relsEntry, "pptx");
  if (presXml === null || relsXml === null) return;
  const order = extractSlideOrder(presXml, slideTargets(relsXml));
  if (isOutOfOrder(order)) {
    collector.add("slide_order_differs", PRESENTATION, { format: "pptx", part: PRESENTATION });
  }
}

function countSlideCharts(xml: string): number {
  let charts = 0;
  for (const tag of ["p:graphicFrame", "a:graphicFrame"]) {
    for (const frame of elements(xml, tag)) {
      if (CHART_OR_DIAGRAM_REF.test(frame.inner ?? "")) charts += 1;
    }
  }
  return charts;
}

function scanSlide(item: InflatedSlide, collector: ReviewCollector): void {
  const loc = { format: "pptx" as const, part: item.part, slide: item.slide };
  if (HIDDEN_SLIDE.test(item.xml)) collector.add("hidden_slide", item.part, loc);
  const pics = countMatches(item.xml, /<p:pic(?=[\s/>])/g);
  if (pics > 0) collector.add("slide_image", item.part, loc, { count: pics, severity: HAS_SLIDE_TEXT.test(item.xml) ? "warn" : "high" });
  const charts = countSlideCharts(item.xml);
  if (charts > 0) collector.add("chart_or_diagram", item.part, loc, { count: charts });
  const tables = countMatches(item.xml, /<a:tbl(?=[\s/>])/g);
  if (tables > 0) collector.add("table_on_slide", item.part, loc, { count: tables });
  const oles = countMatches(item.xml, /<p:oleObj(?=[\s/>])/g);
  if (oles > 0) collector.add("embedded_object", item.part, loc, { count: oles });
}

/** Run all pptx review detectors. */
export function scanPptxReview(input: PptxReviewInput): void {
  for (const slide of input.slides) scanSlide(slide, input.collector);
  for (const entry of input.entries) {
    if (COMMENTS_PART.test(entry.name)) {
      input.collector.add("comments_present", "package", { format: "pptx", part: entry.name });
    }
  }
  if (input.slides.length > 1) checkSlideOrder(input.zip, input.entries, input.collector, input.reader);
}
