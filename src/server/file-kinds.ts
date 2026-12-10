/**
 * The kinds of file Countersign keeps, as the request thread needs them: from
 * a file's name, and the media type of a download. The engine has the same
 * knowledge, but the request thread does not load the engine (D12).
 */
import type { FileKind } from '../engine/types';

export const MIME_TYPES: Readonly<Record<FileKind, string>> = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
};

/** The kind of file a name refers to, from its extension; null when it is neither. */
export function kindFromName(name: string): FileKind | null {
  const ext = name.toLowerCase().split('.').pop();
  if (ext === 'xlsx' || ext === 'xlsm') return 'xlsx';
  if (ext === 'docx') return 'docx';
  return null;
}
