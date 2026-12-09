/**
 * The one reader of an uploaded Office file. `readPackage` reads the archive
 * once and keeps only what it verified:
 *
 * 1. the directory (`zip.ts`), refusing anything inconsistent or spelled two
 *    ways;
 * 2. the part names, which must be canonical: no empty, `.` or `..` segment,
 *    no leading slash or backslash, no control character, and no two alike
 *    but for case;
 * 3. the limits on entries and bytes;
 * 4. every part, inflated once, natively, capped at the size it declares, and
 *    checked against its checksum;
 * 5. every XML part, scanned once (`xml-scan.ts`) with the profile of the
 *    reader that will parse it, which counts what the file declares.
 *
 * No parser is ever given the uploaded bytes. ExcelJS gets a stored archive
 * written from the verified parts under the names read here (`archive`), the
 * writers a JSZip object built from them (`jszip`), the document reader a
 * part's text (`text`). The content of every part is exactly what was
 * verified, so a writer that leaves a part alone writes it back unchanged.
 */
import JSZip from 'jszip';
import { crc32, inflateRawSync } from 'node:zlib';
import { InvalidFileError } from './errors';
import { checkLimit, type Limits } from './limits';
import { scanXml, type XmlHandler } from './xml-scan';
import { findDirectory, readEntries, STORED, type ZipEntry } from './zip';

/** How a reader counts what the XML parts it parses declare. */
export interface ScanProfile {
  /** The handler that counts what a part declares, when it counts anything there. */
  handlerFor?(name: string): XmlHandler | undefined;
  /** Called after each XML part is scanned, with how many elements it has. */
  scanned?(name: string, elements: number): void;
  /** Called once every part has been read. */
  finish?(): void;
}

/** Parts that are XML; every other part (images, binaries) is never parsed as XML. */
export const XML_PART = /\.(xml|rels|vml)$/i;
const CONTROL_CHARACTER_LIMIT = 0x20;
const DELETE = 0x7f;
const BACKSLASH = 0x5c;

const LOCAL_HEADER_SIZE = 30;
const CENTRAL_HEADER_SIZE = 46;
const END_SIZE = 22;
const UTF8_NAME_FLAG = 0x0800;
/** Version 1.0: stored entries need nothing newer. */
const VERSION_STORED = 10;

const unsafeName = (): InvalidFileError =>
  new InvalidFileError(
    'unsafe',
    'The file contains a part with an unsafe name: one that points outside the file, holds control characters, or is spelled in a way programs read differently.',
  );

function isCanonicalName(name: string): boolean {
  for (let i = 0; i < name.length; i++) {
    const code = name.charCodeAt(i);
    if (code < CONTROL_CHARACTER_LIMIT || code === DELETE || code === BACKSLASH) return false;
  }
  if (/^[A-Za-z]:/.test(name)) return false;
  return name.split('/').every((segment) => segment !== '' && segment !== '.' && segment !== '..');
}

/** The parts among the entries: folder markers (a name ending in `/`, no content) are dropped. */
function partsOf(entries: ZipEntry[]): ZipEntry[] {
  const parts: ZipEntry[] = [];
  const seen = new Set<string>();
  for (const entry of entries) {
    const folder = entry.name.endsWith('/');
    if (!isCanonicalName(folder ? entry.name.slice(0, -1) : entry.name)) throw unsafeName();
    if (folder) {
      if (entry.size !== 0) throw unsafeName();
      continue;
    }
    // part names are case-insensitive in Office files
    const key = entry.name.toLowerCase();
    if (seen.has(key))
      throw new InvalidFileError(
        'unsafe',
        'The file contains two parts with the same name, so programs could read different ones.',
      );
    seen.add(key);
    parts.push(entry);
  }
  return parts;
}

function isOverrun(error: unknown): boolean {
  return (
    error instanceof RangeError && (error as { code?: unknown }).code === 'ERR_BUFFER_TOO_LARGE'
  );
}

/** A part's bytes, inflated with a cap at its declared size and checked against its checksum. */
function inflateEntry(bytes: Uint8Array, entry: ZipEntry): Buffer {
  const data = bytes.subarray(entry.dataStart, entry.dataEnd);
  let content: Buffer;
  if (entry.method === STORED) content = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  else {
    try {
      // the cap must be at least 1; an empty part that inflates to a byte fails the size check below
      content = inflateRawSync(data, { maxOutputLength: Math.max(1, entry.size) });
    } catch (error) {
      // the inflater's own message is not passed on
      if (isOverrun(error))
        throw new InvalidFileError(
          'unsafe',
          'A part of the file unpacks to more than it declares, a sign of a file built to exhaust memory.',
        );
      throw new InvalidFileError('damaged', 'The file is damaged: a part cannot be unpacked.');
    }
  }
  if (content.length !== entry.size || crc32(content) !== entry.crc32)
    throw new InvalidFileError(
      'damaged',
      'The file is damaged: a part does not match its checksum.',
    );
  return content;
}

/** A verified part, and where it sits in the package's own archive. */
interface Part {
  name: string;
  encodedName: Buffer;
  crc32: number;
  size: number;
  modified: number;
  headerAt: number;
  dataAt: number;
}

function writeLocalHeader(out: Buffer, part: Part): void {
  const at = part.headerAt;
  out.writeUInt32LE(0x04034b50, at);
  out.writeUInt16LE(VERSION_STORED, at + 4);
  out.writeUInt16LE(UTF8_NAME_FLAG, at + 6);
  out.writeUInt16LE(STORED, at + 8);
  out.writeUInt32LE(part.modified, at + 10);
  out.writeUInt32LE(part.crc32, at + 14);
  out.writeUInt32LE(part.size, at + 18);
  out.writeUInt32LE(part.size, at + 22);
  out.writeUInt16LE(part.encodedName.length, at + 26);
  out.writeUInt16LE(0, at + 28);
  part.encodedName.copy(out, at + LOCAL_HEADER_SIZE);
}

function writeCentralHeader(out: Buffer, part: Part, at: number): number {
  out.writeUInt32LE(0x02014b50, at);
  out.writeUInt16LE(VERSION_STORED, at + 4);
  out.writeUInt16LE(VERSION_STORED, at + 6);
  out.writeUInt16LE(UTF8_NAME_FLAG, at + 8);
  out.writeUInt16LE(STORED, at + 10);
  out.writeUInt32LE(part.modified, at + 12);
  out.writeUInt32LE(part.crc32, at + 16);
  out.writeUInt32LE(part.size, at + 20);
  out.writeUInt32LE(part.size, at + 24);
  out.writeUInt16LE(part.encodedName.length, at + 28);
  out.fill(0, at + 30, at + 42);
  out.writeUInt32LE(part.headerAt, at + 42);
  part.encodedName.copy(out, at + CENTRAL_HEADER_SIZE);
  return at + CENTRAL_HEADER_SIZE + part.encodedName.length;
}

function writeDirectory(out: Buffer, parts: Part[], directoryAt: number): void {
  let at = directoryAt;
  for (const part of parts) at = writeCentralHeader(out, part, at);
  out.writeUInt32LE(0x06054b50, at);
  out.fill(0, at + 4, at + 8);
  out.writeUInt16LE(parts.length, at + 8);
  out.writeUInt16LE(parts.length, at + 10);
  out.writeUInt32LE(at - directoryAt, at + 12);
  out.writeUInt32LE(directoryAt, at + 16);
  out.writeUInt16LE(0, at + 20);
}

/** Place `parts` (local headers and contents, then the directory) in a stored zip of exact size. */
function layout(parts: Part[]): { size: number; directoryAt: number } {
  let at = 0;
  for (const part of parts) {
    part.headerAt = at;
    part.dataAt = at + LOCAL_HEADER_SIZE + part.encodedName.length;
    at = part.dataAt + part.size;
  }
  const directoryAt = at;
  for (const part of parts) at += CENTRAL_HEADER_SIZE + part.encodedName.length;
  return { size: at + END_SIZE, directoryAt };
}

/** An MS-DOS time and date, read as JSZip reads them. */
function dateOf(modified: number): Date {
  return new Date(
    Date.UTC(
      ((modified >>> 25) & 0x7f) + 1980,
      ((modified >>> 21) & 0x0f) - 1,
      (modified >>> 16) & 0x1f,
      (modified >>> 11) & 0x1f,
      (modified >>> 5) & 0x3f,
      (modified & 0x1f) << 1,
    ),
  );
}

/**
 * The verified parts of an Office file, held as a stored zip written here, so
 * handing them to a reader that takes zip bytes copies nothing.
 */
export class Package {
  private readonly byName = new Map<string, Part>();

  constructor(
    private readonly bytes: Buffer,
    private readonly parts: Part[],
    /** the entries as the uploaded archive's directory gave them */
    readonly entries: ZipEntry[],
  ) {
    for (const part of parts) this.byName.set(part.name, part);
  }

  get names(): string[] {
    return this.parts.map((part) => part.name);
  }

  has(name: string): boolean {
    return this.byName.has(name);
  }

  /** A part's content, or undefined when there is no such part. */
  content(name: string): Buffer | undefined {
    const part = this.byName.get(name);
    return part && this.bytes.subarray(part.dataAt, part.dataAt + part.size);
  }

  /** A part's content as UTF-8 text. */
  text(name: string): string | undefined {
    return this.content(name)?.toString('utf8');
  }

  /** A stored zip of the parts `keep` accepts (all of them by default). */
  archive(keep: (name: string) => boolean = () => true): Buffer {
    const kept = this.parts.filter((part) => keep(part.name));
    if (kept.length === this.parts.length) return this.bytes;
    const copies = kept.map((part) => ({ ...part }));
    const { size, directoryAt } = layout(copies);
    const out = Buffer.allocUnsafe(size);
    copies.forEach((copy, i) => {
      writeLocalHeader(out, copy);
      this.bytes.copy(out, copy.dataAt, kept[i].dataAt, kept[i].dataAt + kept[i].size);
    });
    writeDirectory(out, copies, directoryAt);
    return out;
  }

  /** A JSZip object holding the verified parts, for the writers. */
  jszip(): JSZip {
    const zip = new JSZip();
    for (const part of this.parts)
      zip.file(part.name, this.bytes.subarray(part.dataAt, part.dataAt + part.size), {
        binary: true,
        createFolders: false,
        date: dateOf(part.modified),
      });
    return zip;
  }
}

/**
 * Read an Office file: check its archive completely, inflate and verify every
 * part, and scan every XML part, counting with `profile`. Throws
 * `EngineLimitError` or `InvalidFileError`.
 */
export function readPackage(bytes: Uint8Array, limits: Limits, profile?: ScanProfile): Package {
  const directory = findDirectory(bytes);
  checkLimit(limits, 'zipEntries', directory.entries);
  const entries = partsOf(readEntries(bytes, directory));
  let total = 0;
  for (const entry of entries) {
    checkLimit(limits, 'partBytes', entry.size);
    total += entry.size;
  }
  checkLimit(limits, 'uncompressedBytes', total);
  const parts: Part[] = entries.map((entry) => ({
    name: entry.name,
    encodedName: Buffer.from(entry.name, 'utf8'),
    crc32: entry.crc32,
    size: entry.size,
    modified: entry.modified,
    headerAt: 0,
    dataAt: 0,
  }));
  const { size, directoryAt } = layout(parts);
  const out = Buffer.allocUnsafe(size);
  let elements = 0;
  entries.forEach((entry, i) => {
    const part = parts[i];
    inflateEntry(bytes, entry).copy(out, part.dataAt);
    writeLocalHeader(out, part);
    if (!XML_PART.test(part.name)) return;
    const content = out.subarray(part.dataAt, part.dataAt + part.size);
    const count = scanXml(content, profile?.handlerFor?.(part.name), limits.depth);
    elements += count;
    checkLimit(limits, 'elements', elements);
    profile?.scanned?.(part.name, count);
  });
  profile?.finish?.();
  writeDirectory(out, parts, directoryAt);
  return new Package(out, parts, entries);
}

/** Read an Office file (see `readPackage`) and return its entries. */
export function checkArchive(bytes: Uint8Array, limits: Limits, profile?: ScanProfile): ZipEntry[] {
  return readPackage(bytes, limits, profile).entries;
}

/** Read an Office file (see `readPackage`) into a JSZip object built from its verified parts. */
export async function openArchive(
  bytes: Uint8Array,
  limits: Limits,
  profile?: ScanProfile,
): Promise<JSZip> {
  return readPackage(bytes, limits, profile).jszip();
}
