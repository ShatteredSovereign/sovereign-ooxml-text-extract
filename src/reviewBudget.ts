/**
 * Bounded XML reader for extra parts inspected only during review scans.
 *
 * Internal module: not exported from the package entry point.
 *
 * @packageDocumentation
 */

import { decodeXml } from "./encoding.js";
import { withUsualPrefix } from "./namespaces.js";
import type { OoxmlFormat } from "./types.js";
import { stripComments } from "./xml.js";
import { readEntry } from "./zip.js";
import type { ZipEntryMeta } from "./zip.js";

/** Reads additional XML parts for a review scan without exceeding `maxBytes`. */
export class ReviewXmlReader {
  private used = 0;
  private hitLimit = false;
  private readonly maxBytes: number;

  public constructor(maxBytes: number) {
    this.maxBytes = maxBytes;
  }

  /** True when reading an extra review part hit `maxBytes`. */
  public get incomplete(): boolean {
    return this.hitLimit;
  }

  /** Inflate and decode `entry` under the remaining review byte budget, or return `null`. */
  public readXml(zip: Buffer, entry: ZipEntryMeta, format: OoxmlFormat): string | null {
    const remaining = this.maxBytes - this.used;
    if (remaining <= 0) {
      this.hitLimit = true;
      return null;
    }
    const result = readEntry(zip, entry, remaining);
    if ("skipped" in result) {
      if (result.skipped === "size-limit") this.hitLimit = true;
      return null;
    }
    this.used += result.data.length;
    const decoded = decodeXml(result.data);
    return decoded === null ? null : withUsualPrefix(stripComments(decoded), format);
  }
}
