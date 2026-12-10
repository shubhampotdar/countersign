/**
 * Reading the directory of a zip archive: what each entry is called, how big
 * it says it is, how it is compressed and where its bytes are. Only the zips
 * that Office and the common zip libraries write are accepted (one disk, a
 * directory without ZIP64, stored or deflated entries, no encryption), and
 * anything inconsistent is refused: the directory must sit exactly where its
 * end record says and hold exactly the records it counts, every name must be
 * spelled one way only (a Unicode Path field, which JSZip writes, must spell
 * it the same), and every local header must agree with the directory (a
 * streaming writer's ZIP64 local header included). This is the only reader of an
 * uploaded archive; no other program is ever given its bytes (see
 * `archive.ts`), so nothing else could resolve an inconsistency differently.
 */
import { crc32 } from 'node:zlib';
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
  /** its modification time and date, as MS-DOS packs them (date in the high half) */
  modified: number;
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
const FLAG_DATA_DESCRIPTOR = 0x0008;
const FLAG_STRONG_ENCRYPTION = 0x0040;
const FLAG_UTF8_NAME = 0x0800;
/** Info-ZIP's extra field carrying a second, Unicode, name for the entry. */
const UNICODE_PATH_FIELD = 0x7075;
const UNICODE_PATH_VERSION = 1;
/** The extra field carrying 64-bit sizes. */
const ZIP64_FIELD = 0x0001;
const ASCII_LIMIT = 0x7f;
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
 * Find the end-of-central-directory record, which is the last thing in a zip:
 * the last signature in the file, whose record (with its comment) must reach
 * exactly to the end, and the directory it points at must end exactly where
 * the record starts. A record hidden in the comment, or a directory that stops
 * short of the record, is refused.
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
      'The file was packaged with ZIP64, which Excel and Word do not use for a file this size, so it was not saved by them as it is. Open it in Excel or Word, save it, and upload the saved copy.',
    );
  if (reader.u16(end + 8) !== entries) throw damaged('its directory counts its parts twice');
  if (offset + size !== end) throw damaged('its directory is not where its end record says');
  return { entries, offset, size };
}

const UTF8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

const ambiguousName = (): InvalidFileError =>
  new InvalidFileError(
    'unsafe',
    'A part of the file has a name that programs could read in different ways: in an unstated encoding, in invalid UTF-8, or with a second name beside it.',
  );

/**
 * An entry's name: UTF-8 when the entry says so, and then it must be valid;
 * otherwise it must be ASCII, the one encoding every program agrees on.
 */
function decodeName(bytes: Uint8Array, utf8: boolean): string {
  if (utf8) {
    try {
      return UTF8.decode(bytes);
    } catch {
      throw ambiguousName();
    }
  }
  let name = '';
  for (const byte of bytes) {
    if (byte > ASCII_LIMIT) throw ambiguousName();
    name += String.fromCharCode(byte);
  }
  return name;
}

/** The extra fields of a header: each one's id, and where its data starts and ends. */
function* extraFields(
  reader: Reader,
  at: number,
  length: number,
): Generator<{ id: number; start: number; end: number }> {
  const end = at + length;
  for (let field = at; field + 4 <= end;) {
    const start = field + 4;
    const fieldEnd = start + reader.u16(field + 2);
    // what does not fit is padding (zipalign writes some), not a field: no other reader gets these bytes
    if (fieldEnd > end) return;
    yield { id: reader.u16(field), start, end: fieldEnd };
    field = fieldEnd;
  }
}

/**
 * Whether every Unicode Path field in a header spells the entry's name as
 * the header does: version 1, the checksum of the header's name, and the
 * same UTF-8 bytes. JSZip writes one for every name that is not ASCII; one
 * that says anything else is a second name, which programs could read
 * instead of the first.
 */
function unicodePathsAgree(reader: Reader, at: number, length: number, name: Uint8Array): boolean {
  for (const field of extraFields(reader, at, length)) {
    if (field.id !== UNICODE_PATH_FIELD) continue;
    if (field.end - field.start < 5 || reader.bytes[field.start] !== UNICODE_PATH_VERSION)
      return false;
    if (reader.u32(field.start + 1) !== crc32(name)) return false;
    if (!sameBytes(reader.slice(field.start + 5, field.end - field.start - 5), name)) return false;
  }
  return true;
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
    const modified = reader.u32(at + 12);
    const checksum = reader.u32(at + 16);
    const compressedSize = reader.u32(at + 20);
    const size = reader.u32(at + 24);
    const nameLength = reader.u16(at + 28);
    const extraLength = reader.u16(at + 30);
    const commentLength = reader.u16(at + 32);
    const headerStart = reader.u32(at + 42);
    const nameBytes = reader.slice(at + CENTRAL_HEADER_SIZE, nameLength);
    const name = decodeName(nameBytes, (flags & FLAG_UTF8_NAME) !== 0);
    if (!unicodePathsAgree(reader, at + CENTRAL_HEADER_SIZE + nameLength, extraLength, nameBytes))
      throw ambiguousName();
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
    const localExtraAt = headerStart + LOCAL_HEADER_SIZE + localNameLength;
    if (!unicodePathsAgree(reader, localExtraAt, localExtraLength, nameBytes))
      throw ambiguousName();
    checkLocalHeader(reader, headerStart, localExtraAt, localExtraLength, {
      method,
      crc32: checksum,
      compressedSize,
      size,
    });
    const dataStart = headerStart + LOCAL_HEADER_SIZE + localNameLength + localExtraLength;
    const dataEnd = dataStart + compressedSize;
    if (dataEnd > directory.offset) throw damaged('a part runs into the directory');
    entries.push({
      name,
      method,
      crc32: checksum,
      size,
      headerStart,
      dataStart,
      dataEnd,
      modified,
    });
  }
  if (at !== directoryEnd) throw damaged('its directory holds more than its end record counts');
  refuseOverlaps(entries);
  return entries;
}

/**
 * A local header must say what the directory says: the same compression, and
 * the same checksum and sizes unless it defers them to a data descriptor
 * (and then gives zeros or the same values). A size may be in a ZIP64 field
 * of the local header, as streaming writers put it when they cannot know the
 * size in advance; it must then agree in the same way.
 */
function checkLocalHeader(
  reader: Reader,
  at: number,
  extraAt: number,
  extraLength: number,
  central: { method: number; crc32: number; compressedSize: number; size: number },
): void {
  const deferred = (reader.u16(at + 6) & FLAG_DATA_DESCRIPTOR) !== 0;
  const agrees = (local: number, value: number): boolean =>
    local === value || (deferred && local === 0);
  let zip64: { start: number; end: number } | undefined;
  for (const field of extraFields(reader, extraAt, extraLength))
    if (field.id === ZIP64_FIELD) zip64 = field;
  // the 64-bit sizes come in this order, each only when its 32-bit field says so
  let next = zip64?.start ?? 0;
  const size = (offset: number): number => {
    const local = reader.u32(at + offset);
    if (local !== ZIP64_32) return local;
    if (!zip64 || next + 8 > zip64.end)
      throw damaged('the header of a part disagrees with its directory');
    const high = reader.u32(next + 4);
    const value = high === 0 ? reader.u32(next) : Number.NaN;
    next += 8;
    return value;
  };
  const uncompressed = size(22);
  const compressed = size(18);
  if (
    reader.u16(at + 8) !== central.method ||
    !agrees(reader.u32(at + 14), central.crc32) ||
    !agrees(compressed, central.compressedSize) ||
    !agrees(uncompressed, central.size)
  )
    throw damaged('the header of a part disagrees with its directory');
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
