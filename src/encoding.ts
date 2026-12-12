/**
 * Decoding XML part bytes to text: UTF-8, and UTF-16 with or without a byte-order mark.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

/** The byte order of a UTF-16 part, or null when the part is not UTF-16. */
type ByteOrder = "le" | "be" | null;

/** The four signature bytes of data, padded with -1 when it is shorter. */
function head(data: Buffer): number[] {
  return [0, 1, 2, 3].map((i) => data[i] ?? -1);
}

/** True when the first bytes are a UTF-32 byte-order mark (little-endian or big-endian). */
function isUtf32(data: Buffer): boolean {
  const [a, b, c, d] = head(data);
  return (a === 0xff && b === 0xfe && c === 0 && d === 0) || (a === 0 && b === 0 && c === 0xfe && d === 0xff);
}

/**
 * Which UTF-16 byte order data is in, if any. A byte-order mark decides; without one, the
 * NUL byte beside the leading `<` that every XML declaration or root tag starts with does.
 */
function utf16Order(data: Buffer): { order: ByteOrder; bomBytes: number } {
  const [a, b] = head(data);
  if (a === 0xff && b === 0xfe) return { order: "le", bomBytes: 2 };
  if (a === 0xfe && b === 0xff) return { order: "be", bomBytes: 2 };
  if (a === 0x3c && b === 0) return { order: "le", bomBytes: 0 };
  if (a === 0 && b === 0x3c) return { order: "be", bomBytes: 0 };
  return { order: null, bomBytes: 0 };
}

/** Decode UTF-16 bytes in the given order, dropping a trailing odd byte. */
function decodeUtf16(data: Buffer, order: ByteOrder): string {
  const even = Buffer.from(data.subarray(0, data.length & ~1));
  return (order === "be" ? even.swap16() : even).toString("utf16le");
}

/**
 * Decode one XML part to text, or return null when it is UTF-32, which is not supported.
 * UTF-8, with or without a byte-order mark, is the default.
 */
export function decodeXml(data: Buffer): string | null {
  if (isUtf32(data)) return null;
  const { order, bomBytes } = utf16Order(data);
  return order === null ? data.toString("utf8") : decodeUtf16(data.subarray(bomBytes), order);
}
