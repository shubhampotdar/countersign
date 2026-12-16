/**
 * A package in its other form: every Transitional namespace URI and
 * relationship type replaced with its Strict counterpart (ISO/IEC 29500
 * Strict), and the main part marked as Strict, as Office's "Strict Open XML"
 * save writes it. The same file, so every test of a file can be run on both.
 */
import { inflateRawSync } from 'node:zlib';
import { TRANSITIONAL_TO_STRICT } from '../../../src/engine/common/namespaces';
import { DEFLATED, findDirectory, readEntries } from '../../../src/engine/common/zip';
import { buildZip, type RawEntry } from './zip';

export type Form = 'transitional' | 'strict';
export const FORMS: readonly Form[] = ['transitional', 'strict'];

/** One part's text in Strict form. */
export function strictText(name: string, text: string): string {
  let out = text;
  for (const [transitional, strict] of TRANSITIONAL_TO_STRICT)
    out = out.split(transitional).join(strict);
  // the main part says it is Strict, as Office writes it
  if (/(^|\/)document\d*\.xml$/.test(name) && !/w:conformance=/.test(out))
    out = out.replace(/<w:document\b/, '<w:document w:conformance="strict"');
  if (/^xl\/workbook\.xml$/i.test(name) && !/\bconformance=/.test(out))
    out = out.replace(/<((?:\w+:)?workbook)\b/, '<$1 conformance="strict"');
  return out;
}

/** A package (.xlsx, .docx) in Strict form; parts that are not XML as they were. */
export function toStrict(bytes: Buffer): Buffer {
  const entries: RawEntry[] = [];
  for (const entry of readEntries(bytes, findDirectory(bytes))) {
    const stored = bytes.subarray(entry.dataStart, entry.dataEnd);
    const content = entry.method === DEFLATED ? inflateRawSync(stored) : Buffer.from(stored);
    const xml = /\.(xml|rels|vml)$/i.test(entry.name);
    entries.push({
      name: entry.name,
      content: xml ? strictText(entry.name, content.toString('utf8')) : content,
    });
  }
  return buildZip(entries);
}

/** A package in the form given. */
export const inForm = (form: Form, bytes: Buffer): Buffer =>
  form === 'strict' ? toStrict(bytes) : bytes;
