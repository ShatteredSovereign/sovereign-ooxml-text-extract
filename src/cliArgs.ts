/**
 * Argument parsing for the "extract" command. Pure: no I/O.
 *
 * @packageDocumentation
 */

import { parseArgs } from "node:util";
import type { OoxmlFormat } from "./types.js";

/** Largest input file the command reads, in bytes. */
export const MAX_INPUT_BYTES = 256 * 1024 * 1024;

const EXTENSIONS: Readonly<Record<string, OoxmlFormat>> = {
  docx: "docx",
  docm: "docx",
  xlsx: "xlsx",
  xlsm: "xlsx",
  pptx: "pptx",
  pptm: "pptx",
};

const FORMATS: readonly string[] = ["docx", "xlsx", "pptx"];

/** What the extract command was asked to do. */
export type ExtractRequest =
  | { readonly kind: "help" }
  | { readonly kind: "version" }
  | { readonly kind: "error"; readonly message: string }
  | { readonly kind: "extract"; readonly file: string; readonly json: boolean; readonly format: OoxmlFormat };

/** Help text for the extract command. */
export function extractUsage(command: string): string {
  return (
    "Usage: " + command + " extract <file> [--json] [--format docx|xlsx|pptx]\n\n" +
    "Prints the plain text of a .docx, .xlsx or .pptx file (also .docm, .xlsm, .pptm).\n" +
    "The format comes from the file extension unless --format names it.\n\n" +
    "  --json             Print the full result as JSON: text, truncated, entryLimitReached,\n" +
    "                     skippedEntries and emptyReason.\n" +
    "  --format <format>  Read the file as this format, whatever its extension.\n" +
    "  -h, --help         Show this help.\n" +
    "  -v, --version      Show the version.\n\n" +
    "Exit codes: 0 done, 1 the file could not be read or holds no readable document, 2 wrong usage.\n" +
    "Files over " + String(MAX_INPUT_BYTES / (1024 * 1024)) + " MiB are refused.\n"
  );
}

/** The format named by a file's extension, or undefined. */
function formatFromName(file: string): OoxmlFormat | undefined {
  const base = file.slice(Math.max(file.lastIndexOf("/"), file.lastIndexOf("\\")) + 1);
  const dot = base.lastIndexOf(".");
  return dot <= 0 ? undefined : EXTENSIONS[base.slice(dot + 1).toLowerCase()];
}

/**
 * Parse the arguments after the word "extract".
 *
 * @param argv - Arguments after "extract".
 */
export function parseExtractArgs(argv: readonly string[]): ExtractRequest {
  let parsed: ReturnType<typeof parseArgs>;
  try {
    parsed = parseArgs({
      args: [...argv],
      options: {
        json: { type: "boolean" },
        format: { type: "string" },
        help: { type: "boolean", short: "h" },
        version: { type: "boolean", short: "v" },
      },
      allowPositionals: true,
      strict: true,
    });
  } catch (error) {
    // parseArgs throws a TypeError for unknown options and missing option values.
    return { kind: "error", message: (error as Error).message };
  }
  const { values, positionals } = parsed;
  if (values["help"] === true) return { kind: "help" };
  if (values["version"] === true) return { kind: "version" };
  if (positionals.length === 0) return { kind: "error", message: "extract needs a file." };
  if (positionals.length > 1) return { kind: "error", message: "extract reads one file at a time." };
  // parseArgs guarantees a positional is a string; the cast only narrows the declared type.
  const file = positionals[0] as string;
  const named = values["format"];
  if (named !== undefined && !FORMATS.includes(named as string)) {
    return { kind: "error", message: "--format must be docx, xlsx or pptx." };
  }
  const format = named === undefined ? formatFromName(file) : (named as OoxmlFormat);
  if (format === undefined) {
    return { kind: "error", message: "Cannot tell the format from the file name. Use --format docx, xlsx or pptx." };
  }
  return { kind: "extract", file, json: values["json"] === true, format };
}
