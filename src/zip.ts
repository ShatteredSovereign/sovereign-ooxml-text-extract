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
import { isNonRegularEntry, isUnsafeEntryName } from "./zipSafety.js";

const LOCAL_SIGNATURE = 0x04034b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const EOCD_SIGNATURE = 0x06054b50;
const EOCD_MIN_SIZE = 22;
const MAX_COMMENT = 65535;
const MAX_LOCAL_HEADERS = 65535;
const FLAG_ENCRYPTED = 0x0001;
const ZIP64_U16_SENTINEL = 0xffff;
const ZIP64_U32_SENTINEL = 0xffffffff;
const EOCD_COUNT_OFF = 10;
const EOCD_CD_SIZE_OFF = 12;
const EOCD_CD_OFFSET_OFF = 16;
const CENTRAL_NAME_LEN_OFF = 28;
const CENTRAL_EXTRA_LEN_OFF = 30;
const CENTRAL_COMMENT_LEN_OFF = 32;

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
  /** Central-directory external file attributes; `0` when the entry came from a local header. */
  externalAttr: number;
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
 * When the header is missing, truncated, or not a local header, returns an offset
 * past the end so the entry is rejected as unreadable.
 */
const LOCAL_HDR_BYTES = 30;
const LOCAL_NAME_LEN_OFF = 26;
const LOCAL_EXTRA_LEN_OFF = 28;
const LOCAL_UNCOMP_SIZE_OFF = 22;
const CENTRAL_HDR_BYTES = 46;
const CENTRAL_COMP_SIZE_OFF = 20;
const CENTRAL_UNCOMP_SIZE_OFF = 24;
const CENTRAL_LOCAL_HDR_OFF = 42;
const CENTRAL_EXTERNAL_ATTR_OFF = 38;

function dataOffset(zip: Buffer, localOffset: number): number {
  if (localOffset + LOCAL_HDR_BYTES > zip.length) return zip.length + 1;
  if (zip.readUInt32LE(localOffset) !== LOCAL_SIGNATURE) return zip.length + 1;
  const nameLength = zip.readUInt16LE(localOffset + LOCAL_NAME_LEN_OFF);
  const extraLength = zip.readUInt16LE(localOffset + LOCAL_EXTRA_LEN_OFF);
  const dataStart = localOffset + LOCAL_HDR_BYTES + nameLength + extraLength;
  return dataStart > zip.length ? zip.length + 1 : dataStart;
}

/** Inclusive-exclusive span of a usable central directory, or `undefined` when the EOCD cannot name one. */
interface CentralDirectory {
  readonly offset: number;
  readonly end: number;
  readonly count: number;
}

/**
 * Read the EOCD central-directory span. ZIP64 sentinels, a directory that starts
 * after the EOCD, and a size that runs past the EOCD are treated as unusable.
 */
function centralDirectory(zip: Buffer, eocd: number): CentralDirectory | undefined {
  const count = zip.readUInt16LE(eocd + EOCD_COUNT_OFF);
  const size = zip.readUInt32LE(eocd + EOCD_CD_SIZE_OFF);
  const offset = zip.readUInt32LE(eocd + EOCD_CD_OFFSET_OFF);
  if (count === ZIP64_U16_SENTINEL || size === ZIP64_U32_SENTINEL || offset === ZIP64_U32_SENTINEL) {
    return undefined;
  }
  if (offset > eocd || size > eocd - offset) return undefined;
  return { offset, end: offset + size, count };
}

/**
 * Offset just past the central-directory record at `offset`, or `undefined` when
 * the header, name, extra field or comment is truncated or leaves `cdEnd`.
 */
function centralRecordEnd(zip: Buffer, offset: number, cdEnd: number): number | undefined {
  if (offset + CENTRAL_HDR_BYTES > cdEnd) return undefined;
  if (zip.readUInt32LE(offset) !== CENTRAL_SIGNATURE) return undefined;
  const nameLength = zip.readUInt16LE(offset + CENTRAL_NAME_LEN_OFF);
  const extraLength = zip.readUInt16LE(offset + CENTRAL_EXTRA_LEN_OFF);
  const commentLength = zip.readUInt16LE(offset + CENTRAL_COMMENT_LEN_OFF);
  const end = offset + CENTRAL_HDR_BYTES + nameLength + extraLength + commentLength;
  return end <= cdEnd ? end : undefined;
}

/** Decode one central-directory record whose full span has already been bounds-checked. */
function readCentralEntry(zip: Buffer, offset: number): ZipEntryMeta {
  const flags = zip.readUInt16LE(offset + 8);
  const nameLength = zip.readUInt16LE(offset + CENTRAL_NAME_LEN_OFF);
  return {
    name: zip.subarray(offset + CENTRAL_HDR_BYTES, offset + CENTRAL_HDR_BYTES + nameLength).toString("utf8"),
    method: zip.readUInt16LE(offset + 10),
    compressedSize: zip.readUInt32LE(offset + CENTRAL_COMP_SIZE_OFF),
    uncompressedSize: zip.readUInt32LE(offset + CENTRAL_UNCOMP_SIZE_OFF),
    dataStart: dataOffset(zip, zip.readUInt32LE(offset + CENTRAL_LOCAL_HDR_OFF)),
    encrypted: (flags & FLAG_ENCRYPTED) !== 0,
    externalAttr: zip.readUInt32LE(offset + CENTRAL_EXTERNAL_ATTR_OFF),
  };
}

/** Entries listed from an archive, plus whether the central directory was fully walked. */
export interface ZipDirectory {
  /** Entries found in the central directory, or in local headers when that directory is absent. */
  readonly entries: ZipEntryMeta[];
  /**
   * True when an end record named a central directory that could not be walked to the
   * declared entry count and size. Entries already read are still returned.
   */
  readonly incomplete: boolean;
}

/**
 * Read the central directory named by the end record.
 * `undefined` means there is no end record. An unusable or truncated directory is incomplete.
 */
function readCentralDirectory(zip: Buffer): ZipDirectory | undefined {
  const eocd = findEndOfCentralDirectory(zip);
  if (eocd < 0) return undefined;
  const directory = centralDirectory(zip, eocd);
  if (directory === undefined) return { entries: [], incomplete: true };
  const entries: ZipEntryMeta[] = [];
  let offset = directory.offset;
  for (let n = 0; n < directory.count; n++) {
    const next = centralRecordEnd(zip, offset, directory.end);
    if (next === undefined) break;
    entries.push(readCentralEntry(zip, offset));
    offset = next;
  }
  const incomplete = entries.length !== directory.count || offset !== directory.end;
  return { entries, incomplete };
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
      externalAttr: 0,
    });
    offset = dataStart + compressedSize;
  }
  return entries;
}

/**
 * List the entries of a ZIP archive, preferring the central directory.
 * When an end record is present but its directory cannot be walked completely,
 * `incomplete` is true even if local headers recover some entries.
 * Malformed or truncated archives yield fewer entries (possibly none), never an exception.
 */
export function listDirectory(zip: Buffer): ZipDirectory {
  const central = readCentralDirectory(zip);
  if (central === undefined) return { entries: localHeaderEntries(zip), incomplete: false };
  if (central.entries.length > 0) return central;
  return { entries: localHeaderEntries(zip), incomplete: central.incomplete };
}

/**
 * List the entries of a ZIP archive, preferring the central directory.
 * Malformed or truncated archives yield fewer entries (possibly none), never an exception.
 */
export function listEntries(zip: Buffer): ZipEntryMeta[] {
  return listDirectory(zip).entries;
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
  if (isUnsafeEntryName(entry.name) || isNonRegularEntry(entry.name, entry.externalAttr)) return "unsafe-entry";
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
