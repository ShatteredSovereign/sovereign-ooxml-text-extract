/** Builds small ZIP archives for tests, so no binary fixtures are committed. */
import { deflateRawSync } from "node:zlib";

/** One entry to place in a test archive. */
export interface TestEntry {
  name: string;
  /** Uncompressed content. */
  content: string | Buffer;
  /** 0 stored (default), 8 deflate, or any other number to test unsupported methods. */
  method?: number;
  /** General-purpose flag bits. */
  flags?: number;
  /** Override the uncompressed size written in the headers. */
  declaredSize?: number;
  /** Replace the bytes written for the entry's data (keeps declared sizes). */
  rawData?: Buffer;
  /** Central-directory "version made by" field. Default 20. */
  versionMadeBy?: number;
  /** Central-directory external file attributes. Default 0. */
  externalAttr?: number;
}

/** Options for {@link buildZip}. */
export interface BuildOptions {
  /** Write a central directory and end record (default true). */
  central?: boolean;
}

/** Bytes that an entry occupies, after optional compression. */
function entryData(entry: TestEntry): Buffer {
  if (entry.rawData) return entry.rawData;
  const plain = Buffer.from(entry.content);
  return (entry.method ?? 0) === 8 ? deflateRawSync(plain) : plain;
}

/** Build a ZIP archive from `entries`. */
export function buildZip(entries: TestEntry[], options: BuildOptions = {}): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;
  for (const entry of entries) {
    const name = Buffer.from(entry.name);
    const data = entryData(entry);
    const method = entry.method ?? 0;
    const flags = entry.flags ?? 0;
    const size = entry.declaredSize ?? Buffer.from(entry.content).length;

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(size, 22);
    local.writeUInt16LE(name.length, 26);
    locals.push(local, name, data);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(flags, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(size, 24);
    central.writeUInt16LE(entry.versionMadeBy ?? 20, 4);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt32LE((entry.externalAttr ?? 0) >>> 0, 38);
    central.writeUInt32LE(offset, 42);
    centrals.push(central, name);
    offset += 30 + name.length + data.length;
  }
  if (options.central === false) return Buffer.concat(locals);

  const directory = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, directory, end]);
}
