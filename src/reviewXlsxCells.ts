/**
 * Bounded cell-range accumulators and coordinate helpers for SpreadsheetML (.xlsx) review.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { ReviewLocation } from "./reviewTypes.js";

const ASCII_UPPER_A = 65;
const ASCII_BEFORE_A = 64;
const ALPHABET_SIZE = 26;

/** Build a base xlsx location, omitting sheet when unknown. */
export function xlsxLoc(part: string, sheet: string | undefined): { format: "xlsx"; part: string; sheet?: string } {
  return sheet === undefined ? { format: "xlsx", part } : { format: "xlsx", part, sheet };
}

/** Convert a 1-based column number (1 = A, 27 = AA) to Excel column letters. */
export function colLetters(index: number): string {
  let n = index;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % ALPHABET_SIZE;
    out = String.fromCharCode(ASCII_UPPER_A + rem) + out;
    n = Math.floor((n - 1) / ALPHABET_SIZE);
  }
  return out;
}

/** Parse a cell reference like D2 into 1-based column and row numbers, or null. */
export function parseCellRef(ref: string): { col: number; row: number } | null {
  const match = /^([A-Za-z]{1,3})(\d+)$/.exec(ref);
  if (match === null) return null;
  let col = 0;
  for (const ch of (match[1] as string).toUpperCase()) col = col * ALPHABET_SIZE + (ch.charCodeAt(0) - ASCII_BEFORE_A);
  const row = Number(match[2]);
  return row >= 1 ? { col, row } : null;
}

/** True when a merge range like A1:B2 spans more than one row AND more than one column. */
export function spansMultiRowAndCol(ref: string): boolean {
  const colon = ref.indexOf(":");
  if (colon === -1) return false;
  const a = parseCellRef(ref.slice(0, colon));
  const b = parseCellRef(ref.slice(colon + 1));
  return a !== null && b !== null && a.col !== b.col && a.row !== b.row;
}

function formatNumRange(start: number, end: number): string {
  return start === end ? String(start) : String(start) + ":" + String(end);
}

/** Collapse sorted positive numbers into contiguous ranges like "5" or "5:9". */
export function collapseNumbers(nums: readonly number[]): string[] {
  if (nums.length === 0) return [];
  const sorted = [...new Set(nums)].sort((a, b) => a - b);
  const ranges: string[] = [];
  let start = sorted[0] as number;
  let end = start;
  for (let i = 1; i < sorted.length; i++) {
    const n = sorted[i] as number;
    if (n === end + 1) { end = n; continue; }
    ranges.push(formatNumRange(start, end));
    start = n;
    end = n;
  }
  ranges.push(formatNumRange(start, end));
  return ranges;
}

function formatColRange(a: number, b: number): string {
  return a === b ? colLetters(a) : colLetters(a) + ":" + colLetters(b);
}

/** Collapse [min, max] 1-based column intervals into formatted letter ranges like "C:D". */
export function collapseColIntervals(intervals: readonly [number, number][]): string[] {
  if (intervals.length === 0) return [];
  const sorted = [...intervals].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const merged: [number, number][] = [];
  let [start, end] = sorted[0] as [number, number];
  for (let i = 1; i < sorted.length; i++) {
    const [a, b] = sorted[i] as [number, number];
    if (a <= end + 1) { end = Math.max(end, b); continue; }
    merged.push([start, end]);
    start = a;
    end = b;
  }
  merged.push([start, end]);
  return merged.map(([a, b]) => formatColRange(a, b));
}

interface CellRun {
  startRef: string;
  endRef: string;
  endCol: number;
  endRow: number;
  dir: "none" | "col" | "row";
}

function canExtendCol(last: CellRun, parsed: { col: number; row: number }): boolean {
  return (last.dir === "none" || last.dir === "col") && parsed.col === last.endCol && parsed.row === last.endRow + 1;
}

function canExtendRow(last: CellRun, parsed: { col: number; row: number }): boolean {
  return (last.dir === "none" || last.dir === "row") && parsed.row === last.endRow && parsed.col === last.endCol + 1;
}

function tryExtendRun(last: CellRun, parsed: { col: number; row: number }, ref: string): boolean {
  if (last.endCol < 0) return false;
  if (canExtendCol(last, parsed)) { last.endRow = parsed.row; last.endRef = ref; last.dir = "col"; return true; }
  if (canExtendRow(last, parsed)) { last.endCol = parsed.col; last.endRef = ref; last.dir = "row"; return true; }
  return false;
}

/** Bounded streaming accumulator that collapses contiguous cell refs into ranges while tracking exact count. */
export class CellAccumulator {
  public count = 0;
  private readonly runs: CellRun[] = [];
  private readonly maxSamples: number;

  public constructor(maxSamples: number) {
    this.maxSamples = maxSamples;
  }

  private appendRun(ref: string, parsed: { col: number; row: number } | null): void {
    if (this.runs.length >= this.maxSamples) return;
    this.runs.push({ startRef: ref, endRef: ref, endCol: parsed?.col ?? -1, endRow: parsed?.row ?? -1, dir: "none" });
  }

  /** Record one cell reference (or undefined if the cell had no r attribute). */
  public push(ref: string | undefined): void {
    this.count += 1;
    if (ref === undefined || this.maxSamples === 0) return;
    const parsed = parseCellRef(ref);
    const last = this.runs[this.runs.length - 1];
    if (parsed !== null && last !== undefined && tryExtendRun(last, parsed, ref)) return;
    this.appendRun(ref, parsed);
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
}
