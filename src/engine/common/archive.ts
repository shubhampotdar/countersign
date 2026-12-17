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
 * 5. every XML part a reader parses, scanned once (`xml-scan.ts`) with the
 *    profile of that reader, which counts what the file declares. A part no
 *    parser or pattern ever reads (custom XML, say) is carried as verified
 *    bytes: counted for size, never scanned for form, never given to a parser.
 *
 * No parser is ever given the uploaded bytes. ExcelJS gets a stored archive
 * written from the verified, scanned parts under the names read here
 * (`archive`), the writers a JSZip object built from all the verified parts
 * (`jszip`), the document reader a part's text (`text`). A profile may give
 * the parsers a copy of a part that bounds what they build from it (the
 * column spans of a worksheet); the writers always get the content exactly
 * as verified, so a writer that leaves a part alone writes it back unchanged.
 */
import JSZip from 'jszip';
import { crc32, deflateRawSync, inflateRawSync } from 'node:zlib';
import { InvalidFileError } from './errors';
import { checkLimit, type Limits } from './limits';
import { must } from './must';
import { scanXml, type XmlHandler } from './xml-scan';
import { DEFLATED, findDirectory, readEntries, STORED, type ZipEntry } from './zip';

/** How a reader counts what the parts it reads declare. */
export interface ScanProfile {
  /** Called for every part, with its size, before it is unpacked. */
  part?(name: string, size: number): void;
  /**
   * Whether a parser or pattern of the reader ever reads this XML part. One
   * none reads is carried as verified bytes, counted for size but not scanned;
   * every XML part is read when this is absent.
   */
  reads?(name: string): boolean;
  /** The handler that counts what a part declares, when it counts anything there. */
  handlerFor?(name: string): XmlHandler | undefined;
  /** Called after each XML part is scanned, with how many elements it has. */
  scanned?(name: string, elements: number): void;
  /**
   * The content the parsers are given for a part just scanned, when it must
   * differ from the verified content; the writers always get the verified one.
   */
  parserCopy?(name: string, content: Buffer): Buffer | undefined;
  /**
   * Whether a part the scan finds is not well-formed XML may be carried as
   * verified bytes, never given to a parser, instead of the file being
   * refused: a part the reader can do without, which the program that wrote
   * it does not write as XML (legacy VML, where Excel leaves HTML's `<br>`
   * unclosed). A part refused for any other reason (a document type
   * declaration, a limit) is still refused.
   */
  carriedUnscanned?(name: string): boolean;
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
/** Version 2.0: deflated entries. */
const VERSION_DEFLATED = 20;
/** How hard a writer compresses a part it changed: zlib's default. */
const DEFLATE_LEVEL = 6;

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

/** A part name with its escaped ASCII characters (`%41`) read as the characters they stand for. */
function unescapedName(name: string): string {
  return name.replace(/%([0-7][0-9A-Fa-f])/g, (_, hex: string) =>
    String.fromCharCode(Number.parseInt(hex, 16)),
  );
}

/** The parts among the entries: folder markers (a name ending in `/`, no content) are dropped. */
function partsOf(entries: ZipEntry[]): ZipEntry[] {
  const parts: ZipEntry[] = [];
  const seen = new Set<string>();
  const seenPlain = new Set<string>();
  for (const entry of entries) {
    const folder = entry.name.endsWith('/');
    if (!isCanonicalName(folder ? entry.name.slice(0, -1) : entry.name)) throw unsafeName();
    if (folder) {
      if (entry.size !== 0) throw unsafeName();
      continue;
    }
    // part names are case-insensitive in Office files, and a character may be written escaped
    // (`%6F` for `o`): `w%6Frd/document.xml` is `word/document.xml` to a reader that unescapes it
    // (the sixteenth review, should 4)
    const plain = entry.name.toLowerCase();
    const key = unescapedName(entry.name).toLowerCase();
    if (seen.has(key))
      throw new InvalidFileError(
        'unsafe',
        seenPlain.has(plain)
          ? 'The file contains two parts with the same name, so programs could read different ones.'
          : 'The file contains two parts whose names are the same once escaped characters (such as “%6F” for “o”) are read, so programs could read different ones.',
      );
    seen.add(key);
    seenPlain.add(plain);
    parts.push(entry);
  }
  return parts;
}

function isOverrun(error: unknown): boolean {
  return (
    error instanceof RangeError && (error as { code?: unknown }).code === 'ERR_BUFFER_TOO_LARGE'
  );
}

/**
 * A part's bytes, inflated with a cap at its declared size and checked
 * against its checksum. The deflate stream must fill the compressed size:
 * bytes after its end are inflated by no reader, yet a copy carrying the part
 * as bytes would pass them on unchecked.
 */
function inflateEntry(bytes: Uint8Array, entry: ZipEntry): Buffer {
  const data = bytes.subarray(entry.dataStart, entry.dataEnd);
  let content: Buffer;
  let consumed = data.byteLength;
  if (entry.method === STORED) content = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  else {
    try {
      // the cap must be at least 1; an empty part that inflates to a byte fails the size check below
      const inflated = inflateRawSync(data, {
        maxOutputLength: Math.max(1, entry.size),
        info: true,
      }) as unknown as { buffer: Buffer; engine: { bytesWritten: number } };
      content = inflated.buffer;
      consumed = inflated.engine.bytesWritten;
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
  if (consumed !== data.byteLength)
    throw new InvalidFileError(
      'damaged',
      'The file is damaged: a part holds bytes after its compressed data ends.',
    );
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
  /** how the part's bytes are stored (STORED unless given) and how many there are (`size` unless given) */
  method?: number;
  compressedSize?: number;
}

const versionFor = (part: Part): number =>
  part.method === DEFLATED ? VERSION_DEFLATED : VERSION_STORED;

function writeLocalHeader(out: Buffer, part: Part): void {
  const at = part.headerAt;
  out.writeUInt32LE(0x04034b50, at);
  out.writeUInt16LE(versionFor(part), at + 4);
  out.writeUInt16LE(UTF8_NAME_FLAG, at + 6);
  out.writeUInt16LE(part.method ?? STORED, at + 8);
  out.writeUInt32LE(part.modified, at + 10);
  out.writeUInt32LE(part.crc32, at + 14);
  out.writeUInt32LE(part.compressedSize ?? part.size, at + 18);
  out.writeUInt32LE(part.size, at + 22);
  out.writeUInt16LE(part.encodedName.length, at + 26);
  out.writeUInt16LE(0, at + 28);
  part.encodedName.copy(out, at + LOCAL_HEADER_SIZE);
}

function writeCentralHeader(out: Buffer, part: Part, at: number): number {
  out.writeUInt32LE(0x02014b50, at);
  out.writeUInt16LE(versionFor(part), at + 4);
  out.writeUInt16LE(versionFor(part), at + 6);
  out.writeUInt16LE(UTF8_NAME_FLAG, at + 8);
  out.writeUInt16LE(part.method ?? STORED, at + 10);
  out.writeUInt32LE(part.modified, at + 12);
  out.writeUInt32LE(part.crc32, at + 16);
  out.writeUInt32LE(part.compressedSize ?? part.size, at + 20);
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

/** Place `parts` (local headers and contents, then the directory) in a zip of exact size. */
function layout(parts: Part[]): { size: number; directoryAt: number } {
  let at = 0;
  for (const part of parts) {
    part.headerAt = at;
    part.dataAt = at + LOCAL_HEADER_SIZE + part.encodedName.length;
    at = part.dataAt + (part.compressedSize ?? part.size);
  }
  const directoryAt = at;
  for (const part of parts) at += CENTRAL_HEADER_SIZE + part.encodedName.length;
  return { size: at + END_SIZE, directoryAt };
}

/** A time as MS-DOS packs it (date in the high half), in UTC as `dateOf` reads it. */
function dosDateTime(date: Date): number {
  const year = Math.min(Math.max(date.getUTCFullYear(), 1980), 2107);
  return (
    (((year - 1980) << 25) |
      ((date.getUTCMonth() + 1) << 21) |
      (date.getUTCDate() << 16) |
      (date.getUTCHours() << 11) |
      (date.getUTCMinutes() << 5) |
      (date.getUTCSeconds() >> 1)) >>>
    0
  );
}

/** For each JSZip a package made, the entry it made for each part: a writer that changes a part replaces its entry. */
const madeEntries = new WeakMap<JSZip, Map<string, JSZip.JSZipObject>>();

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
  /** each part by its lower-cased name: part names compare without case (OPC) */
  private readonly byLower = new Map<string, Part>();

  /**
   * The part's name as the package spells it, for a name spelled in any case
   * (a relationship's target may differ in case from the part: OPC compares
   * names without case); the name itself when there is no such part.
   */
  nameOf(name: string): string {
    return this.spelled(name);
  }

  private spelled(name: string): string {
    return this.byName.has(name) ? name : (this.byLower.get(name.toLowerCase())?.name ?? name);
  }

  constructor(
    private readonly bytes: Buffer,
    private readonly parts: Part[],
    /** the entries as the uploaded archive's directory gave them */
    readonly entries: ZipEntry[],
    /** the XML parts scanned for form; every other XML part is never given to a parser */
    private readonly scanned: ReadonlySet<string> = new Set(),
    /** the content parsers get for a part, where it differs from the verified content */
    private readonly parserCopies: ReadonlyMap<string, Buffer> = new Map(),
    /** the uploaded archive, whose compressed bytes `entries` point into */
    private readonly uploaded?: Uint8Array,
    /** the name each part read under the standard spelling has in the upload */
    private readonly originals: ReadonlyMap<string, string> = new Map(),
  ) {
    for (const part of parts) {
      this.byName.set(part.name, part);
      this.byLower.set(part.name.toLowerCase(), part);
    }
    const standard = new Map([...originals].map(([name, original]) => [original, name]));
    for (const entry of entries)
      this.uploadedEntries.set(standard.get(entry.name) ?? entry.name, entry);
  }

  private readonly uploadedEntries = new Map<string, ZipEntry>();

  /** Whether a parser may be given the part: it is not XML, or the scan read it. */
  parsable(name: string): boolean {
    return !XML_PART.test(name) || this.scanned.has(this.spelled(name));
  }

  get names(): string[] {
    return this.parts.map((part) => part.name);
  }

  has(name: string): boolean {
    return this.byName.has(this.spelled(name));
  }

  /** A part's content, or undefined when there is no such part. */
  content(name: string): Buffer | undefined {
    const part = this.byName.get(this.spelled(name));
    return part && this.bytes.subarray(part.dataAt, part.dataAt + part.size);
  }

  /**
   * A part's content as UTF-8 text for a parser, without the byte order mark
   * it may start with (the scan skipped it too).
   */
  text(name: string): string | undefined {
    if (this.has(name) && !this.parsable(name))
      throw new Error(
        `Engine invariant broken: a part the scan did not read was given to a parser`,
      );
    const content = this.parserCopies.get(this.spelled(name)) ?? this.content(name);
    if (!content) return undefined;
    const bom = content[0] === 0xef && content[1] === 0xbb && content[2] === 0xbf ? 3 : 0;
    return content.toString('utf8', bom);
  }

  /**
   * A stored zip, for a parser, of the parts `keep` accepts (all of them by
   * default) that a parser may be given, with the parsers' copies. `copy`
   * may give one parser a copy of its own of a part, made from what the
   * parsers get; undefined keeps that.
   */
  archive(
    keep: (name: string) => boolean = () => true,
    copy?: (name: string, content: Buffer) => Buffer | undefined,
  ): Buffer {
    const kept = this.parts.filter((part) => keep(part.name) && this.parsable(part.name));
    const fresh = new Set<string>(this.parserCopies.keys());
    const contents = kept.map((part) => {
      const given =
        this.parserCopies.get(part.name) ??
        this.bytes.subarray(part.dataAt, part.dataAt + part.size);
      const own = copy?.(part.name, given);
      if (own) fresh.add(part.name);
      return own ?? given;
    });
    if (kept.length === this.parts.length && !fresh.size) return this.bytes;
    const copies = kept.map((part, i) =>
      fresh.has(part.name)
        ? { ...part, size: contents[i].length, crc32: crc32(contents[i]) }
        : { ...part },
    );
    const { size, directoryAt } = layout(copies);
    const out = Buffer.allocUnsafe(size);
    copies.forEach((entry, i) => {
      writeLocalHeader(out, entry);
      contents[i].copy(out, entry.dataAt);
    });
    writeDirectory(out, copies, directoryAt);
    return out;
  }

  /** A JSZip object holding the verified parts, for the writers; `write` turns it back into a file. */
  jszip(): JSZip {
    const zip = new JSZip();
    const made = new Map<string, JSZip.JSZipObject>();
    for (const part of this.parts) {
      zip.file(part.name, this.bytes.subarray(part.dataAt, part.dataAt + part.size), {
        binary: true,
        createFolders: false,
        date: dateOf(part.modified),
      });
      made.set(part.name, must(zip.file(part.name), 'the part just added'));
    }
    madeEntries.set(zip, made);
    return zip;
  }

  /**
   * The file a writer made by changing `zip` (from `jszip`), in the order
   * of its parts. A part the writer did not replace is copied as the
   * compressed bytes the upload held, which were verified when the file was
   * read: it is neither inflated nor compressed again, so a workbook's
   * pictures cost the copy and nothing more. A part it replaced or added is
   * compressed here; one it removed is left out.
   */
  async write(zip: JSZip): Promise<Buffer> {
    const made = madeEntries.get(zip);
    const parts: Part[] = [];
    const data: Uint8Array[] = [];
    for (const [name, file] of Object.entries(zip.files)) {
      if (file.dir) continue;
      const entry = this.uploadedEntries.get(name);
      const part = this.byName.get(name);
      // a part read under the standard spelling is written under its own
      const own = this.originals.get(name);
      const spelling =
        own === undefined ? {} : { name: own, encodedName: Buffer.from(own, 'utf8') };
      if (this.uploaded && entry && part && made?.get(name) === file) {
        parts.push({
          ...part,
          ...spelling,
          method: entry.method,
          compressedSize: entry.dataEnd - entry.dataStart,
        });
        data.push(this.uploaded.subarray(entry.dataStart, entry.dataEnd));
        continue;
      }
      const content = await file.async('nodebuffer');
      const deflated = deflateRawSync(content, { level: DEFLATE_LEVEL });
      parts.push({
        name,
        encodedName: Buffer.from(name, 'utf8'),
        crc32: crc32(content),
        size: content.length,
        modified: part?.modified ?? dosDateTime(file.date),
        headerAt: 0,
        dataAt: 0,
        method: DEFLATED,
        compressedSize: deflated.length,
        ...spelling,
      });
      data.push(deflated);
    }
    const { size, directoryAt } = layout(parts);
    const out = Buffer.allocUnsafe(size);
    parts.forEach((part, i) => {
      writeLocalHeader(out, part);
      out.set(data[i], part.dataAt);
    });
    writeDirectory(out, parts, directoryAt);
    return out;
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
  // the main part and its relationships spelled in another case are read under the standard
  // spelling, which every reader (ExcelJS's too) looks for, and written back under their own
  const originals = new Map<string, string>();
  const nameOf = (entry: ZipEntry): string => {
    const standard = STANDARD_SPELLINGS.find(
      (name) => name === entry.name.toLowerCase() && name !== entry.name,
    );
    if (standard === undefined) return entry.name;
    originals.set(standard, entry.name);
    return standard;
  };
  const names = entries.map(nameOf);
  entries.forEach((entry, i) => profile?.part?.(names[i], entry.size));
  const parts: Part[] = entries.map((entry, i) => ({
    name: names[i],
    encodedName: Buffer.from(names[i], 'utf8'),
    crc32: entry.crc32,
    size: entry.size,
    modified: entry.modified,
    headerAt: 0,
    dataAt: 0,
  }));
  const { size, directoryAt } = layout(parts);
  const out = Buffer.allocUnsafe(size);
  let elements = 0;
  const scanned = new Set<string>();
  const parserCopies = new Map<string, Buffer>();
  entries.forEach((entry, i) => {
    const part = parts[i];
    inflateEntry(bytes, entry).copy(out, part.dataAt);
    writeLocalHeader(out, part);
    if (!XML_PART.test(part.name)) return;
    // a part no parser reads is carried as verified bytes
    if (profile?.reads && !profile.reads(part.name)) return;
    const content = out.subarray(part.dataAt, part.dataAt + part.size);
    let count: number;
    try {
      count = scanXml(content, profile?.handlerFor?.(part.name), limits.depth);
    } catch (error) {
      // carried as verified bytes, never given to a parser (`parsable`)
      if (
        error instanceof InvalidFileError &&
        error.code === 'damaged' &&
        profile?.carriedUnscanned?.(part.name)
      )
        return;
      throw error;
    }
    scanned.add(part.name);
    elements += count;
    checkLimit(limits, 'elements', elements);
    profile?.scanned?.(part.name, count);
    const copy = profile?.parserCopy?.(part.name, content);
    if (copy) parserCopies.set(part.name, copy);
  });
  writeDirectory(out, parts, directoryAt);
  return new Package(out, parts, entries, scanned, parserCopies, bytes, originals);
}

/**
 * The parts the readers find at a fixed place (the main part, where
 * main-part.ts accepts it, and its relationships): one spelled in another
 * case is the same part (OPC) and is read under this spelling (the fifteenth
 * review, should 5).
 */
const STANDARD_SPELLINGS = [
  'xl/workbook.xml',
  'xl/_rels/workbook.xml.rels',
  'word/document.xml',
  'word/_rels/document.xml.rels',
];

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
