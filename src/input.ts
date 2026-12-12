/**
 * Checking the caller's input before extraction, and explaining an empty result.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import type { EmptyReason } from "./types.js";

const OLE_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const EOCD_SIGNATURE = 0x06054b50;
const EOCD_MIN_SIZE = 22;
const MAX_COMMENT = 65535;

/**
 * `bytes` as a Buffer without copying when it already is one, or `null` when it
 * is not bytes at all (a string, `null`, a number), which callers sometimes pass by mistake.
 */
export function toBuffer(bytes: unknown): Buffer | null {
  if (Buffer.isBuffer(bytes)) return bytes;
  if (bytes instanceof Uint8Array) return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes instanceof ArrayBuffer) return Buffer.from(bytes);
  return null;
}

/** True when `zip` contains an end-of-central-directory record, so it is a ZIP even with a prefix. */
function hasEndRecord(zip: Buffer): boolean {
  const lowest = Math.max(0, zip.length - EOCD_MIN_SIZE - MAX_COMMENT);
  for (let i = zip.length - EOCD_MIN_SIZE; i >= lowest; i--) {
    if (zip.readUInt32LE(i) === EOCD_SIGNATURE) return true;
  }
  return false;
}

/**
 * Why `zip` cannot hold text parts, judged from its container, or `null` when it
 * is a ZIP archive (which may still hold no parts for the requested format).
 */
export function containerProblem(zip: Buffer): EmptyReason | null {
  if (zip.length >= OLE_SIGNATURE.length && zip.subarray(0, OLE_SIGNATURE.length).equals(OLE_SIGNATURE)) {
    return "encrypted";
  }
  const startsWithLocalHeader =
    zip.length >= 4 && zip.readUInt32LE(0) === 0x04034b50;
  const startsWithEmptyArchive = zip.length >= 4 && zip.readUInt32LE(0) === EOCD_SIGNATURE;
  return startsWithLocalHeader || startsWithEmptyArchive || hasEndRecord(zip) ? null : "not-a-zip";
}
