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
 * it, and only when it is named once. Part names compare without case, and a
 * percent-escaped plain character is that character (OPC), so
 * `xl/Workbook.xml` and `xl/work%62ook.xml` are the standard part (the
 * fifteenth review, should 5); any other name is refused, as reading every
 * part through another main part's path is not supported (limitations.md): anything else is refused with a plain
 * reason. The engine's readers (`readWorkbook`, `readDocument`) and the
 * server's `mainPartType` all ask this one function, so they read the same
 * part.
 */
import { InvalidFileError } from './errors';
import { DEFAULT_LIMITS } from './limits';
import type { KnownKind } from './file-kinds';
import { RELATIONSHIPS } from './namespaces';
import { readRelationships, resolveTarget, isInternalTarget } from './relationships';

/** The office document relationship's type, in either form of Open XML; nothing else is one. */
const OFFICE_DOCUMENT_TYPES = new Set(
  Object.values(RELATIONSHIPS).map((namespace) => `${namespace}/officeDocument`),
);

/** A value as XML Schema collapses an xsd:anyURI: runs of tab, newline, return and space made one space, and trimmed. */
function collapsed(value: string | undefined): string {
  return (value ?? '').replace(/[\t\n\r ]+/g, ' ').trim();
}

const SAVE_AGAIN = 'Save it again in Excel or Word and upload the saved copy.';

/** A part name with each percent-escape of a plain (unreserved) character written as that character. */
function unescapedPlain(name: string): string {
  return name.replace(/%([0-9a-f]{2})/gi, (escape, hex: string) => {
    const char = String.fromCharCode(Number.parseInt(hex, 16));
    return /[A-Za-z0-9\-._~]/.test(char) ? char : escape;
  });
}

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
  const { relationships, unread } = readRelationships(rootRelationships ?? '', maxDepth);
  // a relationship Office would read and the engine cannot: which part it names is unknown
  if (unread)
    throw new InvalidFileError(
      'unsafe',
      `The file’s list of its parts holds an entry that cannot be read, so which part Excel or Word would open is not certain. ${SAVE_AGAIN}`,
    );
  // the type exactly, in either form (the server's eleventh look: a look-alike type ending in
  // /officeDocument was taken for it); outside the package or not, each one counts
  // the server's twelfth look: Type is an xsd:anyURI, whose whitespace collapses, so Office may take a
  // type written with spaces around it for the office document's, or may not: refused either way
  if (
    relationships.some(
      (rel) =>
        !OFFICE_DOCUMENT_TYPES.has(rel.type) && OFFICE_DOCUMENT_TYPES.has(collapsed(rel.type)),
    )
  )
    throw new InvalidFileError(
      'unsafe',
      `The file names a main part with its relationship type written with spaces around it, so which part Excel or Word would open is not certain. ${SAVE_AGAIN}`,
    );
  const named = relationships.filter((rel) => OFFICE_DOCUMENT_TYPES.has(rel.type));
  if (!named.length) {
    // only a look-alike: Excel and Word find no main part (the eleventh look, minor 7)
    if (relationships.some((rel) => (rel.type ?? '').endsWith('/officeDocument')))
      throw new InvalidFileError(
        'unsafe',
        `The file names its main part with a relationship type Excel and Word do not know, so they would find no document in it. ${SAVE_AGAIN}`,
      );
    return null;
  }
  if (named.length > 1)
    throw new InvalidFileError(
      'unsafe',
      `The file names more than one main part, so which one Excel or Word would open is not certain. ${SAVE_AGAIN}`,
    );
  // only Internal, or none, is inside the package (the twelfth look: `external` was read as inside)
  if (!isInternalTarget(named[0].mode))
    throw new InvalidFileError(
      'unsafe',
      `The file names a main part outside itself, so there is nothing in it for Excel or Word to open. ${SAVE_AGAIN}`,
    );
  const part = resolveTarget('', named[0].target ?? '');
  const spelled = unescapedPlain(part).toLowerCase();
  for (const kind of Object.keys(MAIN_PARTS) as KnownKind[])
    if (spelled === MAIN_PARTS[kind]) return { kind, part: MAIN_PARTS[kind] };
  throw new InvalidFileError(
    'unsafe',
    `The file keeps its main part at “${part.slice(0, 200)}”, not where Excel or Word keep it, so what is compared could differ from what opens. Save it again in Excel or Word and upload the saved copy.`,
  );
}
