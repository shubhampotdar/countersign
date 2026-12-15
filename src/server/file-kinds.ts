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
