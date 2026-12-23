#!/usr/bin/env node
/**
 * Extract plain text from the sample .docx, .xlsx and .pptx files committed in
 * test/fixtures/, and show the diagnostics extractOoxml() returns.
 *
 * Run from the repository root after `npm run build`:
 *   node examples/extract-text.mjs
 * Or pass your own files:
 *   node examples/extract-text.mjs path/to/report.docx
 */
import { readFile } from "node:fs/promises";
import { extname, join } from "node:path";
import { extractOoxml } from "../dist/index.js";

const FORMATS = { ".docx": "docx", ".docm": "docx", ".xlsx": "xlsx", ".xlsm": "xlsx", ".pptx": "pptx", ".pptm": "pptx" };

const fixtures = join(import.meta.dirname, "..", "test", "fixtures");
const files = process.argv.length > 2
  ? process.argv.slice(2)
  : ["sample.docx", "sample.xlsx", "sample.pptx"].map((name) => join(fixtures, name));

for (const file of files) {
  const format = FORMATS[extname(file).toLowerCase()];
  if (format === undefined) {
    console.error(`${file}: not a .docx, .xlsx or .pptx file`);
    process.exitCode = 2;
    continue;
  }
  const result = extractOoxml(await readFile(file), format, { review: true });
  const preview = result.text.length > 300 ? result.text.slice(0, 300) + "..." : result.text;
  console.log(`== ${file} (${format})`);
  console.log(preview.trim());
  console.log(`truncated: ${String(result.truncated)}, skipped parts: ${String(result.skippedEntries.length)}, review tier: ${result.review?.tier ?? "n/a"}`);
  console.log("");
}
