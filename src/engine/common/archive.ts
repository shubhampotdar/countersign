/**
 * The one way the engine opens an Office file. Before any parser sees the
 * bytes:
 *
 * 1. the archive's directory is checked against the limits (how many parts,
 *    how big they say they are, how much the whole file expands) and its
 *    part names against the rules (none may leave the archive or repeat);
 * 2. every part is inflated once, natively, with a cap at the size it
 *    declares, so a part that lies about its size stops as soon as it
 *    overruns, and its checksum is verified;
 * 3. an XML part with a document type declaration is refused, because the
 *    XML parsers behind ExcelJS and the document reader would expand the
 *    entities it declares.
 *
 * Only then do JSZip, ExcelJS or the document reader inflate it again for
 * themselves, now knowing exactly how big every part is.
 */
import JSZip from 'jszip';
import { crc32, inflateRawSync } from 'node:zlib';
import { InvalidFileError } from './errors';
import { checkLimit, type Limits } from './limits';
import { findDirectory, readEntries, STORED, type ZipEntry } from './zip';

/** Called with each part's inflated bytes while the archive is checked, to count what it declares. */
export type EntryVisitor = (name: string, content: Buffer) => void;

/** The parts XML parsers read; other parts (images, binaries, SVG) are never parsed as XML. */
const XML_PART = /\.(xml|rels|vml)$/i;
const DOCUMENT_TYPE_DECLARATION = '<!DOCTYPE';
const CONTROL_CHARACTER_LIMIT = 0x20;

function isSafeName(name: string): boolean {
  if (!name || name.startsWith('/') || name.includes('\\') || /^[A-Za-z]:/.test(name)) return false;
  for (let i = 0; i < name.length; i++)
    if (name.charCodeAt(i) < CONTROL_CHARACTER_LIMIT) return false;
  return !name.split('/').includes('..');
}

function checkNames(entries: ZipEntry[]): void {
  const seen = new Set<string>();
  for (const { name } of entries) {
    if (!isSafeName(name))
      throw new InvalidFileError(
        'unsafe',
        'The file contains a part with an unsafe name: one that points outside the file or holds control characters.',
      );
    // part names are case-insensitive in Office files
    const key = name.toLowerCase();
    if (seen.has(key))
      throw new InvalidFileError(
        'unsafe',
        'The file contains two parts with the same name, so programs could read different ones.',
      );
    seen.add(key);
  }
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
      if (isOverrun(error))
        throw new InvalidFileError(
          'unsafe',
          'A part of the file unpacks to more than it declares, a sign of a file built to exhaust memory.',
          { cause: error },
        );
      throw new InvalidFileError('damaged', 'The file is damaged: a part cannot be unpacked.', {
        cause: error,
      });
    }
  }
  if (content.length !== entry.size || crc32(content) !== entry.crc32)
    throw new InvalidFileError(
      'damaged',
      'The file is damaged: a part does not match its checksum.',
    );
  return content;
}

/**
 * Check an archive completely, calling `visit` with each part's content.
 * Returns its entries; throws `EngineLimitError` or `InvalidFileError`.
 */
export function checkArchive(bytes: Uint8Array, limits: Limits, visit?: EntryVisitor): ZipEntry[] {
  const directory = findDirectory(bytes);
  checkLimit(limits, 'zipEntries', directory.entries);
  const entries = readEntries(bytes, directory);
  checkNames(entries);
  let total = 0;
  for (const entry of entries) {
    checkLimit(limits, 'partBytes', entry.size);
    total += entry.size;
  }
  checkLimit(limits, 'uncompressedBytes', total);
  checkLimit(limits, 'compressionRatio', total / bytes.length);
  for (const entry of entries) {
    const content = inflateEntry(bytes, entry);
    if (XML_PART.test(entry.name) && content.includes(DOCUMENT_TYPE_DECLARATION))
      throw new InvalidFileError(
        'unsafe',
        'The file contains XML with a document type declaration. Office never writes one, and one can make an XML reader expand text without end.',
      );
    visit?.(entry.name, content);
  }
  return entries;
}

/** Check an archive (see `checkArchive`), then open it with JSZip. */
export async function openArchive(
  bytes: Uint8Array,
  limits: Limits,
  visit?: EntryVisitor,
): Promise<JSZip> {
  checkArchive(bytes, limits, visit);
  return JSZip.loadAsync(bytes);
}
