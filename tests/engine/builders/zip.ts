/**
 * A zip writer for tests that build hostile archives: every header field can
 * be made to lie, which no real zip library allows.
 */
import { crc32, deflateRawSync } from 'node:zlib';

export interface RawEntry {
  name: string;
  content: Uint8Array | string;
  /** deflated unless stored */
  stored?: boolean;
  /** the uncompressed size the headers declare, if not the real one */
  declaredSize?: number;
  /** the checksum the headers declare, if not the real one */
  declaredCrc?: number;
  /** general-purpose flags (bit 0: encrypted, bit 11: UTF-8 name) */
  flags?: number;
  /** compression method, if not 0 (stored) or 8 (deflated) */
  method?: number;
  /** the name written in the local header, if not `name` */
  localName?: string;
  /** an extra field for the central directory record */
  extra?: Uint8Array;
  /** declare that this stored entry's data runs over every entry after it, as overlapping bombs do */
  coverFollowing?: boolean;
  /** an extra field for the local header */
  localExtra?: Uint8Array;
  /**
   * write the local header as a streaming writer does: sizes deferred to a
   * data descriptor, 0xFFFFFFFF in the 32-bit fields and a ZIP64 field holding
   * these sizes ([uncompressed, compressed]; zeros when absent)
   */
  streamedZip64?: { sizes?: [number, number] };
  /** bytes after the end of the deflate stream, inside the compressed size: data no reader inflates */
  trailing?: Uint8Array;
}

const LOCAL = 0x04034b50;
const CENTRAL = 0x02014b50;
const END = 0x06054b50;
/** 1 January 1980, the earliest date a zip can hold, as DOS packs it. */
const DOS_DATE = 0x21;

interface Laid {
  entry: RawEntry;
  name: Buffer;
  data: Buffer;
  size: number;
  crc: number;
  method: number;
  offset: number;
}

function header(fields: [bytes: 2 | 4, value: number][]): Buffer {
  const out = Buffer.alloc(fields.reduce((n, [bytes]) => n + bytes, 0));
  let at = 0;
  for (const [bytes, value] of fields) {
    if (bytes === 2) out.writeUInt16LE(value, at);
    else out.writeUInt32LE(value >>> 0, at);
    at += bytes;
  }
  return out;
}

const DATA_DESCRIPTOR = 0x08074b50;
const ZIP64_FIELD = 0x0001;
const ZIP64_32 = 0xffffffff;

/** A ZIP64 extra field holding an uncompressed and a compressed size. */
function zip64Field([uncompressed, compressed]: [number, number]): Buffer {
  const field = Buffer.alloc(20);
  field.writeUInt16LE(ZIP64_FIELD, 0);
  field.writeUInt16LE(16, 2);
  field.writeBigUInt64LE(BigInt(uncompressed), 4);
  field.writeBigUInt64LE(BigInt(compressed), 12);
  return field;
}

function localHeader(laid: Laid): Buffer {
  const name = Buffer.from(laid.entry.localName ?? laid.entry.name, 'utf8');
  const streamed = laid.entry.streamedZip64;
  const extra = Buffer.concat([
    laid.entry.localExtra ?? new Uint8Array(),
    streamed ? zip64Field(streamed.sizes ?? [0, 0]) : new Uint8Array(),
  ]);
  return Buffer.concat([
    header([
      [4, LOCAL],
      [2, streamed ? 45 : 20],
      [2, (laid.entry.flags ?? 0) | (streamed ? 0x0008 : 0)],
      [2, laid.method],
      [2, 0],
      [2, DOS_DATE],
      [4, streamed ? 0 : laid.crc],
      [4, streamed ? ZIP64_32 : laid.data.length],
      [4, streamed ? ZIP64_32 : laid.size],
      [2, name.length],
      [2, extra.length],
    ]),
    name,
    extra,
  ]);
}

/** The data descriptor a streaming writer puts after an entry's data, with 64-bit sizes. */
function dataDescriptor(laid: Laid): Buffer {
  const out = Buffer.alloc(24);
  out.writeUInt32LE(DATA_DESCRIPTOR, 0);
  out.writeUInt32LE(laid.crc >>> 0, 4);
  out.writeBigUInt64LE(BigInt(laid.data.length), 8);
  out.writeBigUInt64LE(BigInt(laid.size), 16);
  return out;
}

function centralHeader(laid: Laid): Buffer {
  const extra = laid.entry.extra ?? new Uint8Array();
  return Buffer.concat([
    header([
      [4, CENTRAL],
      [2, 20],
      [2, 20],
      [2, laid.entry.flags ?? 0],
      [2, laid.method],
      [2, 0],
      [2, DOS_DATE],
      [4, laid.crc],
      [4, laid.data.length],
      [4, laid.size],
      [2, laid.name.length],
      [2, extra.length],
      [2, 0],
      [2, 0],
      [2, 0],
      [4, 0],
      [4, laid.offset],
    ]),
    laid.name,
    extra,
  ]);
}

/** Build a zip archive from raw entries, in order. */
export function buildZip(entries: RawEntry[], comment = ''): Buffer {
  const laid: Laid[] = entries.map((entry) => {
    const content = Buffer.from(entry.content);
    const stored = entry.stored ?? false;
    return {
      entry,
      name: Buffer.from(entry.name, 'utf8'),
      data: stored
        ? content
        : Buffer.concat([deflateRawSync(content), entry.trailing ?? new Uint8Array()]),
      size: entry.declaredSize ?? content.length,
      crc: entry.declaredCrc ?? crc32(content),
      method: entry.method ?? (stored ? 0 : 8),
      offset: 0,
    };
  });
  const chunks: Buffer[] = [];
  let length = 0;
  for (const item of laid) {
    item.offset = length;
    const descriptor = item.entry.streamedZip64 ? [dataDescriptor(item)] : [];
    for (const chunk of [localHeader(item), item.data, ...descriptor]) {
      chunks.push(chunk);
      length += chunk.length;
    }
  }
  const locals = Buffer.concat(chunks);
  // an entry that covers those after it is rewritten now that their bytes exist
  for (const item of laid) {
    if (!item.entry.coverFollowing) continue;
    const dataStart = item.offset + localHeader(item).length;
    const covered = locals.subarray(dataStart);
    item.data = Buffer.from(covered);
    item.size = covered.length;
    item.crc = crc32(covered);
    localHeader(item).copy(locals, item.offset);
  }
  const central = Buffer.concat(laid.map(centralHeader));
  const commentBytes = Buffer.from(comment, 'latin1');
  const end = header([
    [4, END],
    [2, 0],
    [2, 0],
    [2, laid.length],
    [2, laid.length],
    [4, central.length],
    [4, locals.length],
    [2, commentBytes.length],
  ]);
  return Buffer.concat([locals, central, end, commentBytes]);
}

/** Where the end-of-central-directory record of a zip built here starts. */
export function endRecordOffset(zip: Buffer): number {
  return zip.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
}
