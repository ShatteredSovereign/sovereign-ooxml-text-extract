/**
 * Minimal, bounds-checked reader for the parts of the ZIP format that Office
 * files use: stored and deflate entries, with the central directory when it is
 * present and local headers as a fallback.
 *
 * Internal module: not exported from the package entry point. ZIP64, multi-disk
 * archives and encryption are not supported.
 *
 * @packageDocumentation
 */

import { inflateRawSync } from "node:zlib";
import type { EntrySkipReason } from "./types.js";

const LOCAL_SIGNATURE = 0x04034b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const EOCD_SIGNATURE = 0x06054b50;
const EOCD_MIN_SIZE = 22;
const MAX_COMMENT = 65535;
const MAX_LOCAL_HEADERS = 65535;
const FLAG_ENCRYPTED = 0x0001;

/** Where an entry's bytes live, as declared by the archive. */
export interface ZipEntryMeta {
  /** Path inside the archive. */
  name: string;
  /** Compression method: 0 stored, 8 deflate. */
  method: number;
  /** Compressed size in bytes. */
  compressedSize: number;
  /** Declared uncompressed size in bytes. */
  uncompressedSize: number;
  /** Offset of the entry's data within the archive. */
  dataStart: number;
  /** True when the general-purpose flags mark the entry as encrypted. */
  encrypted: boolean;
}

/** Offset of the end-of-central-directory record, or -1 if there is none. */
function findEndOfCentralDirectory(zip: Buffer): number {
  const lowest = Math.max(0, zip.length - EOCD_MIN_SIZE - MAX_COMMENT);
  for (let i = zip.length - EOCD_MIN_SIZE; i >= lowest; i--) {
    if (zip.readUInt32LE(i) === EOCD_SIGNATURE) return i;
  }
  return -1;
}

/**
 * Offset where a local entry's data starts, given the offset of its local header.
 * When the header lies outside the archive, returns an offset past the end so the
 * entry is rejected as unreadable.
 */
const LOCAL_HDR_BYTES = 30;
const LOCAL_NAME_LEN_OFF = 26;
const LOCAL_EXTRA_LEN_OFF = 28;
const LOCAL_UNCOMP_SIZE_OFF = 22;
const CENTRAL_HDR_BYTES = 46;
const CENTRAL_COMP_SIZE_OFF = 20;
const CENTRAL_UNCOMP_SIZE_OFF = 24;
const CENTRAL_LOCAL_HDR_OFF = 42;

function dataOffset(zip: Buffer, localOffset: number): number {
  if (localOffset + LOCAL_HDR_BYTES > zip.length) return zip.length + 1;
  return localOffset + LOCAL_HDR_BYTES + zip.readUInt16LE(localOffset + LOCAL_NAME_LEN_OFF) + zip.readUInt16LE(localOffset + LOCAL_EXTRA_LEN_OFF);
}

/** Read entries from the central directory. Returns `[]` when there is none. */
function centralDirectoryEntries(zip: Buffer): ZipEntryMeta[] {
  const eocd = findEndOfCentralDirectory(zip);
  if (eocd < 0) return [];
  const count = zip.readUInt16LE(eocd + 10);
  let offset = zip.readUInt32LE(eocd + 16);
  const entries: ZipEntryMeta[] = [];
  for (let n = 0; n < count && offset + CENTRAL_HDR_BYTES <= zip.length; n++) {
    if (zip.readUInt32LE(offset) !== CENTRAL_SIGNATURE) break;
    const flags = zip.readUInt16LE(offset + 8);
    const nameLength = zip.readUInt16LE(offset + 28);
    const extraLength = zip.readUInt16LE(offset + 30);
    const commentLength = zip.readUInt16LE(offset + 32);
    if (offset + CENTRAL_HDR_BYTES + nameLength > zip.length) break;
    entries.push({
      name: zip.subarray(offset + CENTRAL_HDR_BYTES, offset + CENTRAL_HDR_BYTES + nameLength).toString("utf8"),
      method: zip.readUInt16LE(offset + 10),
      compressedSize: zip.readUInt32LE(offset + CENTRAL_COMP_SIZE_OFF),
      uncompressedSize: zip.readUInt32LE(offset + CENTRAL_UNCOMP_SIZE_OFF),
      dataStart: dataOffset(zip, zip.readUInt32LE(offset + CENTRAL_LOCAL_HDR_OFF)),
      encrypted: (flags & FLAG_ENCRYPTED) !== 0,
    });
    offset += CENTRAL_HDR_BYTES + nameLength + extraLength + commentLength;
  }
  return entries;
}

/** Read entries by walking local headers. Used when there is no central directory. */
function localHeaderEntries(zip: Buffer): ZipEntryMeta[] {
  const entries: ZipEntryMeta[] = [];
  let offset = 0;
  while (entries.length < MAX_LOCAL_HEADERS && offset + LOCAL_HDR_BYTES <= zip.length && zip.readUInt32LE(offset) === LOCAL_SIGNATURE) {
    const flags = zip.readUInt16LE(offset + 6);
    const compressedSize = zip.readUInt32LE(offset + 18);
    const nameLength = zip.readUInt16LE(offset + 26);
    const extraLength = zip.readUInt16LE(offset + 28);
    const dataStart = offset + 30 + nameLength + extraLength;
    if (dataStart + compressedSize > zip.length) break;
    entries.push({
      name: zip.subarray(offset + LOCAL_HDR_BYTES, offset + LOCAL_HDR_BYTES + nameLength).toString("utf8"),
      method: zip.readUInt16LE(offset + 8),
      compressedSize,
      uncompressedSize: zip.readUInt32LE(offset + LOCAL_UNCOMP_SIZE_OFF),
      dataStart,
      encrypted: (flags & FLAG_ENCRYPTED) !== 0,
    });
    offset = dataStart + compressedSize;
  }
  return entries;
}

/**
 * List the entries of a ZIP archive, preferring the central directory.
 * Malformed or truncated archives yield fewer entries (possibly none), never an exception.
 */
export function listEntries(zip: Buffer): ZipEntryMeta[] {
  const central = centralDirectoryEntries(zip);
  return central.length > 0 ? central : localHeaderEntries(zip);
}

/** Parts smaller than this are never judged by compression ratio: small parts are cheap either way. */
const RATIO_FLOOR_BYTES = 1024 * 1024;

/**
 * True when `data` is suspiciously compressible under `maxRatio`. Only parts of at least
 * 1 MiB are judged, and only when the caller set a finite, positive ratio.
 */
function overRatio(data: Buffer, compressedSize: number, maxRatio: number | undefined): boolean {
  if (maxRatio === undefined || !Number.isFinite(maxRatio) || maxRatio <= 0) return false;
  if (data.length < RATIO_FLOOR_BYTES) return false;
  return data.length > maxRatio * Math.max(1, compressedSize);
}

/** The outcome of reading one entry: its bytes, or the reason it was skipped. */
export type ReadResult = { data: Buffer } | { skipped: EntrySkipReason };

/**
 * Read one entry's uncompressed bytes within a byte budget.
 *
 * @param zip - The whole archive.
 * @param entry - The entry to read.
 * @param budget - Bytes still available for uncompressed XML.
 * @param maxRatio - Optional compression-ratio limit (see `maxCompressionRatio`).
 */
function precheckEntry(entry: ZipEntryMeta, budget: number, zipLength: number): EntrySkipReason | undefined {
  if (entry.encrypted) return "encrypted";
  if (entry.method !== 0 && entry.method !== 8) return "unsupported-compression";
  if (entry.uncompressedSize > budget) return "size-limit";
  if (entry.dataStart + entry.compressedSize > zipLength) return "inflate-error";
  return undefined;
}

function inflateBounded(raw: Buffer, budget: number, maxRatio?: number): ReadResult {
  try {
    const data = inflateRawSync(raw, { maxOutputLength: Math.max(1, budget) });
    return overRatio(data, raw.length, maxRatio) ? { skipped: "compression-ratio" } : { data };
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    return { skipped: code === "ERR_BUFFER_TOO_LARGE" ? "size-limit" : "inflate-error" };
  }
}

/** Read one ZIP entry's uncompressed bytes within `budget` and optional `maxRatio`. */
export function readEntry(zip: Buffer, entry: ZipEntryMeta, budget: number, maxRatio?: number): ReadResult {
  const skip = precheckEntry(entry, budget, zip.length);
  if (skip !== undefined) return { skipped: skip };
  const raw = zip.subarray(entry.dataStart, entry.dataStart + entry.compressedSize);
  if (entry.method === 0) return raw.length > budget ? { skipped: "size-limit" } : { data: raw };
  return inflateBounded(raw, budget, maxRatio);
}
