/**
 * Diagnostic cross-hint for the one unsupported input this package is most often handed by mistake: a PDF.
 *
 * The hint is only ever appended to an error message on standard error. It never changes standard
 * output, JSON results, exit codes or successful runs.
 *
 * @packageDocumentation
 */

/** Appended to the error when the input is a PDF. */
export const PDF_HINT = "For PDF files, see sovereign-pdf-extract (https://github.com/ShatteredSovereign/sovereign-pdf-extract).";

const PDF_MAGIC = Buffer.from("%PDF-");
/** The PDF specification lets the header sit anywhere in the first 1024 bytes. */
const PDF_HEADER_WINDOW = 1024;

/** The lower-cased extension of a path's file name, or "" when it has none. */
export function extensionOf(file: string): string {
  const base = file.slice(Math.max(file.lastIndexOf("/"), file.lastIndexOf("\\")) + 1);
  const dot = base.lastIndexOf(".");
  return dot <= 0 ? "" : base.slice(dot + 1).toLowerCase();
}

/** True when the path names a .pdf file, whatever the letter case. */
export function hasPdfExtension(file: string): boolean {
  return extensionOf(file) === "pdf";
}

/** True when `bytes` carry the PDF header in the first 1024 bytes. */
export function hasPdfHeader(bytes: Uint8Array): boolean {
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).subarray(0, PDF_HEADER_WINDOW + PDF_MAGIC.length).includes(PDF_MAGIC);
}

/**
 * `message` with the PDF hint appended when the input is a PDF, by name or by content.
 *
 * @param message - The error message as it would be printed without the hint.
 * @param file - The input path.
 * @param bytes - The input bytes, when they were read.
 */
export function withPdfHint(message: string, file: string, bytes?: Uint8Array): string {
  const pdf = hasPdfExtension(file) || (bytes !== undefined && hasPdfHeader(bytes));
  return pdf ? message + " " + PDF_HINT : message;
}
