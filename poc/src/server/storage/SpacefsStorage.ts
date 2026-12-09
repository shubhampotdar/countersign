/**
 * STUB — not used by the POC and never called. Shows where spacefs.com plugs in.
 *
 * spacefs is "infinite file storage that streams files rather than keeping them
 * on local disk". In production this adapter replaces LocalBlobStorage:
 *
 *  - put(): stream the upload straight into spacefs under a content-addressed
 *    key (sha-256 computed while streaming), so the app server never holds the
 *    whole file. Large workbooks (hundreds of MB) never touch app-server disk.
 *  - get(): today the engine needs the whole file in memory (ExcelJS/JSZip).
 *    With spacefs we would add `open(hash): ReadableStream` and range reads so
 *    the parsers can read only the parts of the zip they need
 *    (xl/workbook.xml, one sheet at a time, word/document.xml).
 *  - Office add-ins (Excel/Word "Save as new version" buttons) would upload to
 *    spacefs directly with a pre-signed URL; the app then only records the hash.
 *  - Desktop sync: users open files from a spacefs-mounted folder, so "download,
 *    edit, upload" becomes "edit in place, then propose as a version".
 *
 * Interface is identical, so swapping is a one-line change in server/index.ts.
 */
import type { StorageAdapter } from './StorageAdapter';

export interface SpacefsConfig {
  endpoint: string; // e.g. https://api.spacefs.com
  bucket: string;
  token: string;
}

export class SpacefsStorage implements StorageAdapter {
  readonly name = 'spacefs (not connected)';
  constructor(readonly config: SpacefsConfig) {}
  async put(_data: Buffer): Promise<string> {
    throw new Error('SpacefsStorage is a stub in this POC');
  }
  async get(_hash: string): Promise<Buffer> {
    throw new Error('SpacefsStorage is a stub in this POC');
  }
  async has(_hash: string): Promise<boolean> {
    throw new Error('SpacefsStorage is a stub in this POC');
  }
  async size(_hash: string): Promise<number> {
    throw new Error('SpacefsStorage is a stub in this POC');
  }
}
