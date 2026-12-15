/**
 * A file's own kind by its name, for a new version of it: a version keeps the file's extension
 * (an .xlsm workbook stays .xlsm, its macros with it), so an upload is held to that one.
 */
import { acceptFor, kindFromName, type FileKind } from '../engine/browser';

/** The extension of a name, dotted and lower-case: ".xlsm"; "" when it has none. */
function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot < 0 ? '' : name.slice(dot).toLowerCase();
}

/** A name with an extension of `kind`; a name without one gives no own extension. */
function ownExtension(fileName: string, kind: FileKind): string | null {
  return kindFromName(fileName) === kind ? extensionOf(fileName) : null;
}

/** What the picker offers for a new version of `fileName`: its own extension, or the kind's when the name has none. */
export function acceptForVersion(fileName: string, kind: FileKind): string {
  return ownExtension(fileName, kind) ?? acceptFor(kind);
}

/** The app a person saves the file from. */
function appFor(kind: FileKind): string {
  return kind === 'xlsx' ? 'Excel' : 'Word';
}

/** Why `chosen` cannot be a new version of `fileName`, in words; null when it can. */
export function otherKindWords(fileName: string, kind: FileKind, chosen: string): string | null {
  const own = ownExtension(fileName, kind);
  const theirs = extensionOf(chosen);
  if (own === null || theirs === own) return null;
  return `${chosen} is ${theirs || 'without an extension'}, and ${fileName} is ${own}: a new version must be ${own} too. Save it as ${own} in ${appFor(kind)}, or choose another file.`;
}
