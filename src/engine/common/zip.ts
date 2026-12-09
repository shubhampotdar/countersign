/**
 * Reading the directory of a zip archive: what each entry is called, how big
 * it says it is, how it is compressed and where its bytes are. Only the zip
 * that Office writes is accepted (one disk, no ZIP64, stored or deflated
 * entries, no encryption), and anything inconsistent is refused, because two
 * programs that resolve an inconsistency differently would read two different
 * files from the same bytes.
 */
import { InvalidFileError } from './errors';

export interface ZipEntry {
  name: string;
  /** 0: stored, 8: deflated */
  method: number;
  crc32: number;
  /** uncompressed size, as the directory declares it */
  size: number;
  /** where the entry's local header starts */
  headerStart: number;
  /** where its (compressed) bytes start and end */
  dataStart: number;
  dataEnd: number;
}

/** Where the central directory is, from the end-of-directory record. */
export interface ZipDirectory {
  entries: number;
  offset: number;
  size: number;
}

export const STORED = 0;
export const DEFLATED = 8;

const LOCAL_HEADER_SIGNATURE = 0x04034b50;
const CENTRAL_HEADER_SIGNATURE = 0x02014b50;
const END_SIGNATURE = 0x06054b50;
const ZIP64_LOCATOR_SIGNATURE = 0x07064b50;
const LOCAL_HEADER_SIZE = 30;
const CENTRAL_HEADER_SIZE = 46;
const END_SIZE = 22;
const ZIP64_LOCATOR_SIZE = 20;
const MAX_COMMENT_SIZE = 0xffff;
/** The value a 16- or 32-bit field holds when the real one is in a ZIP64 record. */
const ZIP64_16 = 0xffff;
const ZIP64_32 = 0xffffffff;
const FLAG_ENCRYPTED = 0x0001;
const FLAG_STRONG_ENCRYPTION = 0x0040;
const FLAG_UTF8_NAME = 0x0800;
/** Info-ZIP's extra field carrying a second, Unicode, name for the entry. */
const UNICODE_PATH_FIELD = 0x7075;
/** The first bytes of an OLE compound file: .xls, .doc, and every password-protected Office file. */
const OLE_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

const damaged = (what: string): InvalidFileError =>
  new InvalidFileError('damaged', `The file is damaged: ${what}.`);

/** Bounds-checked little-endian reads; reading past the end means the file is cut short. */
class Reader {
  private readonly view: DataView;

  constructor(readonly bytes: Uint8Array) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  u16(at: number): number {
    if (at < 0 || at + 2 > this.bytes.length) throw damaged('it ends too soon');
    return this.view.getUint16(at, true);
  }

  u32(at: number): number {
    if (at < 0 || at + 4 > this.bytes.length) throw damaged('it ends too soon');
    return this.view.getUint32(at, true);
  }

  slice(at: number, length: number): Uint8Array {
    if (at < 0 || at + length > this.bytes.length) throw damaged('it ends too soon');
    return this.bytes.subarray(at, at + length);
  }
}

function startsWith(bytes: Uint8Array, prefix: number[]): boolean {
  return prefix.every((byte, i) => bytes[i] === byte);
}

/**
 * Find the end-of-central-directory record, which is the last thing in a zip.
 * The last signature in the file is the one used, as JSZip does, and its
 * record must reach exactly to the end, so a fake record hidden in the comment
 * is refused rather than read by one program and skipped by another.
 */
export function findDirectory(bytes: Uint8Array): ZipDirectory {
  const reader = new Reader(bytes);
  if (bytes.length < 4 || reader.u32(0) !== LOCAL_HEADER_SIGNATURE) {
    if (startsWith(bytes, OLE_SIGNATURE))
      throw new InvalidFileError(
        'not-a-package',
        'This is an old binary Office file (.xls or .doc) or a password-protected one. Save it from Office as .xlsx or .docx without a password and try again.',
      );
    throw new InvalidFileError(
      'not-a-package',
      'This is not an Office file: .xlsx and .docx files are zip archives, and this is not one.',
    );
  }
  const lowest = Math.max(0, bytes.length - END_SIZE - MAX_COMMENT_SIZE);
  let end = -1;
  for (let at = bytes.length - 4; at >= lowest; at--) {
    if (reader.u32(at) === END_SIGNATURE) {
      end = at;
      break;
    }
  }
  if (end < 0) throw damaged('its end is missing, as if the download was cut short');
  if (end + END_SIZE + reader.u16(end + 20) !== bytes.length)
    throw damaged('its directory record does not match its length');
  if (reader.u16(end + 4) !== 0 || reader.u16(end + 6) !== 0)
    throw new InvalidFileError('unsupported', 'The file is split across several disks.');
  const entries = reader.u16(end + 10);
  const size = reader.u32(end + 12);
  const offset = reader.u32(end + 16);
  const zip64 =
    entries === ZIP64_16 ||
    size === ZIP64_32 ||
    offset === ZIP64_32 ||
    (end >= ZIP64_LOCATOR_SIZE && reader.u32(end - ZIP64_LOCATOR_SIZE) === ZIP64_LOCATOR_SIGNATURE);
  if (zip64)
    throw new InvalidFileError(
      'unsupported',
      'The file uses ZIP64, an extension only needed for archives far larger than any Office file.',
    );
  if (reader.u16(end + 8) !== entries) throw damaged('its directory counts its parts twice');
  if (offset + size > end) throw damaged('its directory lies outside it');
  return { entries, offset, size };
}

const UTF8 = new TextDecoder('utf-8', { fatal: false });

/**
 * An entry's name as JSZip reads it: UTF-8 when the entry says so, otherwise
 * one character per byte.
 */
function decodeName(bytes: Uint8Array, utf8: boolean): string {
  if (utf8) return UTF8.decode(bytes);
  let name = '';
  for (const byte of bytes) name += String.fromCharCode(byte);
  return name;
}

/** The Unicode name an entry carries in an extra field, if it has one. */
function unicodePath(reader: Reader, at: number, length: number): string | undefined {
  const end = at + length;
  for (let field = at; field + 4 <= end;) {
    const id = reader.u16(field);
    const size = reader.u16(field + 2);
    // version (1 byte) and the CRC of the ordinary name (4 bytes) come first
    if (id === UNICODE_PATH_FIELD && size >= 5)
      return UTF8.decode(reader.slice(field + 9, size - 5));
    field += 4 + size;
  }
  return undefined;
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  return a.length === b.length && a.every((byte, i) => byte === b[i]);
}

/** Read every entry of the central directory and check it against its local header. */
export function readEntries(bytes: Uint8Array, directory: ZipDirectory): ZipEntry[] {
  const reader = new Reader(bytes);
  const entries: ZipEntry[] = [];
  const directoryEnd = directory.offset + directory.size;
  let at = directory.offset;
  for (let i = 0; i < directory.entries; i++) {
    if (at + CENTRAL_HEADER_SIZE > directoryEnd) throw damaged('its directory is cut short');
    if (reader.u32(at) !== CENTRAL_HEADER_SIGNATURE) throw damaged('its directory is garbled');
    const flags = reader.u16(at + 8);
    const method = reader.u16(at + 10);
    const crc32 = reader.u32(at + 16);
    const compressedSize = reader.u32(at + 20);
    const size = reader.u32(at + 24);
    const nameLength = reader.u16(at + 28);
    const extraLength = reader.u16(at + 30);
    const commentLength = reader.u16(at + 32);
    const headerStart = reader.u32(at + 42);
    const nameBytes = reader.slice(at + CENTRAL_HEADER_SIZE, nameLength);
    const name = decodeName(nameBytes, (flags & FLAG_UTF8_NAME) !== 0);
    const otherName = unicodePath(reader, at + CENTRAL_HEADER_SIZE + nameLength, extraLength);
    if (otherName !== undefined && otherName !== name)
      throw new InvalidFileError(
        'unsafe',
        'A part of the file carries two different names, so programs could read it differently.',
      );
    if (flags & (FLAG_ENCRYPTED | FLAG_STRONG_ENCRYPTION))
      throw new InvalidFileError('unsupported', 'Parts of the file are encrypted.');
    if (method !== STORED && method !== DEFLATED)
      throw new InvalidFileError(
        'unsupported',
        'Parts of the file are compressed with a method Office does not use.',
      );
    if (method === STORED && compressedSize !== size)
      throw damaged('an uncompressed part has two different sizes');
    at += CENTRAL_HEADER_SIZE + nameLength + extraLength + commentLength;
    if (at > directoryEnd) throw damaged('its directory is cut short');

    if (
      headerStart + LOCAL_HEADER_SIZE > directory.offset ||
      reader.u32(headerStart) !== LOCAL_HEADER_SIGNATURE
    )
      throw damaged('a part is not where its directory says');
    const localNameLength = reader.u16(headerStart + 26);
    const localExtraLength = reader.u16(headerStart + 28);
    if (!sameBytes(reader.slice(headerStart + LOCAL_HEADER_SIZE, localNameLength), nameBytes))
      throw new InvalidFileError(
        'unsafe',
        'A part of the file has one name in its directory and another in its header, so programs could read it differently.',
      );
    const dataStart = headerStart + LOCAL_HEADER_SIZE + localNameLength + localExtraLength;
    const dataEnd = dataStart + compressedSize;
    if (dataEnd > directory.offset) throw damaged('a part runs into the directory');
    entries.push({ name, method, crc32, size, headerStart, dataStart, dataEnd });
  }
  refuseOverlaps(entries);
  return entries;
}

/**
 * Entries whose bytes overlap are how the most effective zip bombs reuse one
 * small compressed block thousands of times; no zip writer produces them.
 */
function refuseOverlaps(entries: ZipEntry[]): void {
  const byPosition = [...entries];
  byPosition.sort((a, b) => a.headerStart - b.headerStart);
  for (let i = 1; i < byPosition.length; i++) {
    if (byPosition[i].headerStart < byPosition[i - 1].dataEnd)
      throw new InvalidFileError(
        'unsafe',
        'Parts of the file overlap, a construction used to make a small file unpack to an enormous size.',
      );
  }
}
