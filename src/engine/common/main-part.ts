/**
 * The main part of an Office package, as Office finds it: the one part the
 * package's root relationships (`_rels/.rels`) name as its office document.
 * Excel opens the workbook that relationship names, Word the document, so
 * whatever compares or merges a file must read that part and no other (the
 * server's tenth look, security must: a package naming `a/xl/workbook.xml`
 * was compared by its ordinary `xl/workbook.xml` and showed one workbook
 * while Excel opened another).
 *
 * Only the standard part is accepted, where Excel and Word themselves keep
 * it, and only when it is named once: anything else is refused with a plain
 * reason. The engine's readers (`readWorkbook`, `readDocument`) and the
 * server's `mainPartType` all ask this one function, so they read the same
 * part.
 */
import { InvalidFileError } from './errors';
import { DEFAULT_LIMITS } from './limits';
import type { KnownKind } from './file-kinds';
import { parseRelationships, resolveTarget } from './relationships';

/** The root relationships part. */
export const ROOT_RELATIONSHIPS = '_rels/.rels';

/** Where Excel and Word keep each kind's main part. */
export const MAIN_PARTS: Readonly<Record<KnownKind, string>> = {
  xlsx: 'xl/workbook.xml',
  docx: 'word/document.xml',
};

export interface MainPart {
  kind: KnownKind;
  part: string;
}

/**
 * The main part the root relationships name, and its kind: null when they
 * name none (not an Office package). Refused when they name more than one, or
 * one that is not the standard part of either kind.
 */
export function mainPartOf(
  rootRelationships: string | undefined,
  maxDepth = DEFAULT_LIMITS.depth,
): MainPart | null {
  const named = parseRelationships(rootRelationships ?? '', maxDepth).filter(
    (rel) => (rel.type ?? '').endsWith('/officeDocument') && rel.mode !== 'External',
  );
  if (!named.length) return null;
  if (named.length > 1)
    throw new InvalidFileError(
      'unsafe',
      'The file names more than one main part, so which one Excel or Word would open is not certain. Save it again in Excel or Word and upload the saved copy.',
    );
  const part = resolveTarget('', named[0].target ?? '');
  for (const kind of Object.keys(MAIN_PARTS) as KnownKind[])
    if (part === MAIN_PARTS[kind]) return { kind, part };
  throw new InvalidFileError(
    'unsafe',
    `The file keeps its main part at “${part.slice(0, 200)}”, not where Excel or Word keep it, so what is compared could differ from what opens. Save it again in Excel or Word and upload the saved copy.`,
  );
}
