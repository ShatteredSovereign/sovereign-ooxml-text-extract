/**
 * Worksheet text: one line per row, with every cell in its own grid column.
 *
 * Internal module: not exported from the package entry point.
 *
 * Excel omits empty cells and rows, and a merged range stores its value in the
 * first cell only, so a cell's position comes from its `r` reference (`C1`), not
 * from its place in the XML. Cells without a reference follow the previous cell.
 *
 * @packageDocumentation
 */

import { attribute, decodeEntities, decodeEscapes, elements, joinedText, removeElements } from "./xml.js";
import type { XmlElement } from "./xml.js";

/** Columns in a worksheet (A to XFD). References beyond it are not trusted. */
const MAX_COLUMNS = 16_384;

/**
 * The most tabs a part may spend on empty-column padding, whatever its size. It lets
 * one full-width row keep its alignment in a small part.
 */
const MIN_PADDING = MAX_COLUMNS;

/** What one worksheet may still spend. Shared by all of its rows. */
interface Budget {
  /** Tabs still available for padding. */
  padding: number;
  /** Characters of text still available. */
  chars: number;
  /** Optional hook called when padding reaches its cap. */
  onPaddingCapped: (() => void) | undefined;
}

/** The zero-based column of a cell reference such as `C1`, or `null` when it has none. */
function columnIndex(reference: string | undefined): number | null {
  const letters = /^([A-Za-z]{1,3})\d*$/.exec(reference ?? "")?.[1];
  if (letters === undefined) return null;
  let column = 0;
  for (const letter of letters) column = column * 26 + (letter.toUpperCase().charCodeAt(0) - 64);
  return column <= MAX_COLUMNS ? column - 1 : null;
}

/** The display text of one cell, given its attributes and inner XML. */
function cellText(attributes: string, inner: string, shared: readonly string[]): string {
  const type = attribute(attributes, "t");
  if (type === "inlineStr") return joinedText(removeElements(inner, "rPh"));
  const value = /<v(?:\s[^<>]*)?>([^<]*)<\/v>/.exec(inner)?.[1];
  if (value === undefined) return "";
  if (type === "s") return shared[Number(value)] ?? "";
  return type === "str" ? decodeEscapes(decodeEntities(value)) : decodeEntities(value);
}

/**
 * One row's text. Cells are separated by one tab, plus one more for each empty column
 * between them. A reference that does not move right (a repeat or out-of-order cell)
 * is placed after the previous cell instead.
 */
function rowText(cells: readonly XmlElement[], shared: readonly string[], budget: Budget): string | null {
  let line = "";
  let previous = -1;
  for (const cell of cells) {
    const column = Math.max(columnIndex(attribute(cell.attrs, "r")) ?? 0, previous + 1);
    // Padding is capped so a hostile `r="XFD1"` on thousands of cells cannot multiply the output.
    const wanted = column - previous - 1;
    const extra = Math.min(wanted, budget.padding);
    if (wanted > extra) budget.onPaddingCapped?.();
    budget.padding -= extra;
    const piece = "\t".repeat(previous < 0 ? extra : extra + 1) + cellText(cell.attrs, cell.inner ?? "", shared);
    // A shared string can be referenced by any number of cells, so a small part can stand for far more
    // text than it holds. Stop before the text outgrows the budget (or the longest string JavaScript allows).
    budget.chars -= piece.length;
    if (budget.chars < 0) return null;
    line += piece;
    previous = column;
  }
  return line;
}

/** The row number written on a `<row>`, or `null` when it has none. */
function rowNumber(row: XmlElement): number | null {
  const written = attribute(row.attrs, "r");
  return written !== undefined && /^\d+$/.test(written) ? Number(written) : null;
}

/**
 * Text of a worksheet: one line per row, one tab between cells, empty columns kept.
 * Missing rows between two written rows show as a single blank line. Parts without
 * any `<row>` are read as one row.
 *
 * @param xml - The worksheet part.
 * @param shared - The workbook's shared strings.
 * @param maxChars - The most text the sheet may produce. Shared strings let a small sheet repeat a
 *   large string, so output is not bounded by the size of the XML.
 * @returns The text, or `null` when it would be longer than `maxChars`.
 */
export function sheetText(
  xml: string,
  shared: readonly string[],
  maxChars: number,
  onPaddingCapped?: () => void,
): string | null {
  const rows = elements(xml, "row");
  const budget: Budget = { padding: Math.max(xml.length, MIN_PADDING), chars: maxChars, onPaddingCapped };
  const lines: string[] = [];
  let last: number | null = null;
  for (const row of rows.length > 0 ? rows : [{ outer: xml, attrs: "", inner: xml }]) {
    const number = rowNumber(row) ?? (last === null ? null : last + 1);
    if (last !== null && number !== null && number > last + 1) lines.push("");
    if (number !== null) last = Math.max(number, last ?? 0);
    const line = rowText(elements(row.inner ?? "", "c"), shared, budget);
    if (line === null) return null;
    lines.push(line);
  }
  return lines.join("\n");
}
