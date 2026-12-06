/**
 * Type-level smoke test: compiled with `tsc --noEmit` against the installed
 * package's declarations. It must compile under strict consumer settings.
 */
import { readFile } from "node:fs/promises";
import {
  extractOoxml,
  extractOoxmlText,
  type EntrySkipReason,
  type ExtractOptions,
  type ExtractTextOptions,
  type Extraction,
  type OoxmlFormat,
  type SkippedEntry,
} from "sovereign-ooxml-text-extract";

const FORMATS: Record<string, OoxmlFormat> = { docx: "docx", xlsx: "xlsx", pptx: "pptx" };

export async function textOf(path: string): Promise<string | null> {
  const format = FORMATS[path.split(".").pop() ?? ""];
  if (!format) return null;
  const options: ExtractOptions = { maxEntries: 64, maxXmlBytes: 16 * 1024 * 1024, maxOutputChars: 100_000 };
  const result: Extraction = extractOoxml(await readFile(path), format, options);
  const reasons: EntrySkipReason[] = result.skippedEntries.map((s: SkippedEntry) => s.reason);
  if (reasons.length > 0 || result.truncated || result.entryLimitReached) console.warn(reasons);
  return result.text;
}

const textOptions: ExtractTextOptions = {
  maxEntries: 1024,
  onIncomplete: (extraction: Extraction): void => console.warn(extraction.entryLimitReached),
};
export const plain: string = extractOoxmlText(new Uint8Array(0), "docx", textOptions);
