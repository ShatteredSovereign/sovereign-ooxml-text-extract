/**
 * Fail-closed checks for ZIP entry names and Unix file modes.
 *
 * Internal module: not exported from the package entry point. Office packages
 * never need path-traversal names, device nodes or symlinks, so those entries
 * are refused instead of being read as document parts.
 *
 * @packageDocumentation
 */

const UNIX_TYPE_MASK = 0xf000;
const UNIX_REGULAR = 0x8000;
const DRIVE_ABSOLUTE = /^[A-Za-z]:/;

/** Decode `%2e%2e`-style segments when the name is valid percent-encoding. */
function decodedName(name: string): string {
  try {
    return decodeURIComponent(name);
  } catch {
    // Invalid percent-encoding is left as written; the raw checks still apply.
    return name;
  }
}

/** True when a raw or decoded name contains a null byte, backslash or leading slash. */
function hasUnsafeSeparators(name: string): boolean {
  return name.includes("\0") || name.includes("\\") || name.startsWith("/");
}

/** True when any path segment is `..`. */
function hasDotDotSegment(name: string): boolean {
  return name.split(/[/\\]/).includes("..");
}

/** True when one spelling of the name is not a plain relative path. */
function isUnsafeSpelling(name: string): boolean {
  return hasUnsafeSeparators(name) || DRIVE_ABSOLUTE.test(name) || hasDotDotSegment(name);
}

/**
 * True when `name` is not a plain relative archive path: empty, a null byte,
 * a backslash, an absolute, UNC or drive-letter path, or a `..` segment
 * (including after percent-decoding).
 *
 * @param name - Entry name as stored in the ZIP headers.
 */
export function isUnsafeEntryName(name: string): boolean {
  if (name === "") return true;
  return isUnsafeSpelling(name) || isUnsafeSpelling(decodedName(name));
}

/**
 * True when the entry is a directory name or a Unix mode that is not a regular
 * file (symlink, FIFO, device, socket). Mode `0` is treated as a regular file,
 * which is what DOS-created Office archives store.
 *
 * @param name - Entry name as stored in the ZIP headers.
 * @param externalAttr - Central-directory external file attributes; `0` for local-header fallbacks.
 */
export function isNonRegularEntry(name: string, externalAttr: number): boolean {
  if (name.endsWith("/") || name.endsWith("\\")) return true;
  const type = (externalAttr >>> 16) & UNIX_TYPE_MASK;
  return type !== 0 && type !== UNIX_REGULAR;
}
