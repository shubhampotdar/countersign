/**
 * The kinds of file Countersign keeps, for the request thread: the one table
 * (src/engine/common/file-kinds.ts), taken through the engine's browser entry,
 * which the request thread may load (D12).
 */
import { FILE_KINDS, type KnownKind } from '../engine/browser';

export { FILE_KINDS, kindFromName, mimeOf } from '../engine/browser';

/**
 * The extension a file made from `name` is given: its own when it is one of
 * `kind`'s (a macro workbook stays .xlsm, which Excel requires), else the kind's own.
 */
export function extensionFor(name: string, kind: KnownKind): string {
  const own = name.slice(name.lastIndexOf('.') + 1).toLowerCase();
  const { extensions } = FILE_KINDS[kind];
  return name.includes('.') && extensions.includes(own) ? own : extensions[0];
}

/**
 * Each Office file's main-part content type (lower-cased), by the extension
 * Excel or Word requires for it, and what a person calls it. Countersign keeps
 * the extensions FILE_KINDS lists; the others are here to name what was sent
 * instead. A file's content keeps to its extension: an upload whose main part
 * has another type is refused (`file_kind_mismatch`), as Excel and Word open
 * none under another kind's extension.
 */
export const MAIN_PART_TYPES: Readonly<Record<string, { type: string; called: string }>> = {
  xlsx: {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
    called: 'a workbook without macros (.xlsx)',
  },
  xlsm: {
    type: 'application/vnd.ms-excel.sheet.macroenabled.main+xml',
    called: 'a macro workbook (.xlsm)',
  },
  xltx: {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
    called: 'a workbook template (.xltx)',
  },
  xltm: {
    type: 'application/vnd.ms-excel.template.macroenabled.main+xml',
    called: 'a macro workbook template (.xltm)',
  },
  xlam: {
    type: 'application/vnd.ms-excel.addin.macroenabled.main+xml',
    called: 'an Excel add-in (.xlam)',
  },
  docx: {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
    called: 'a document without macros (.docx)',
  },
  docm: {
    type: 'application/vnd.ms-word.document.macroenabled.main+xml',
    called: 'a macro document (.docm)',
  },
  dotx: {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
    called: 'a document template (.dotx)',
  },
  dotm: {
    type: 'application/vnd.ms-word.template.macroenabledtemplate.main+xml',
    called: 'a macro document template (.dotm)',
  },
};

/** The extension whose main part has `type` (lower-cased); null for none in the table. */
export function extensionOfType(type: string | null): string | null {
  if (type === null) return null;
  const found = Object.entries(MAIN_PART_TYPES).find(([, kind]) => kind.type === type);
  return found ? found[0] : null;
}
