/**
 * Writing documents: start from Main's .docx and rebuild the body from the
 * original paragraph XML of whichever side each paragraph came from, so
 * formatting, numbering and styles survive. Only paragraphs whose wording was
 * typed during conflict resolution get new runs (copying the first run's format).
 */
import { uniqueBookmarkIds, withoutBookmarks } from './bookmarks';
import { applyEdits } from './word-merge';
import type { Document, Element, Node } from '@xmldom/xmldom';
import { InvalidEditError } from '../common/errors';
import { limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { must } from '../common/must';
import { plural } from '../common/text';
import {
  formOfNamespace,
  formOfPackage,
  relationshipPrefixes,
  relationshipType,
  RELATIONSHIPS,
  WORD_MAIN,
} from '../common/namespaces';
import { DOMParser } from '@xmldom/xmldom';
import type JSZip from 'jszip';
import type { Package } from '../common/archive';
import { validatePackage, type PackageProblem } from '../common/validate';
import { mergeDocxParts } from './unmodelled';
import { LIST_USERS, listRenumbering, renumbered } from './keyed-parts';
import { PartCarrier, relativeTarget } from './carry';
import {
  documentRelationships,
  noteReferences,
  notePartPaths,
  notesById,
  NOTE_PARTS,
  partRoot,
  SPECIAL_NOTE,
  type NoteChoice,
  type NoteKind,
} from './items';
import type { DocItemPlan, DocOrigin } from './merge';
import { DOCUMENT_PART } from './size-check';
import { SECTION, withPageSetup } from './page-setup';
import { bodyGroups, loadDocx, readDocument, visibleCells, type LoadedDocx } from './parse';
import {
  escapeAttribute,
  missingDeclarations,
  namespacesInScope,
  withBody,
  writeNode,
  XmlOut,
} from './xml-out';
import {
  childElements,
  wordElement,
  contentBeyondText,
  withEdits,
  firstRunProperties,
  rebuildChildren,
  serialize,
  textRun,
} from './word-xml';
import { oneAtATime } from '../common/one-at-a-time';

/*
 * Nothing here edits a body or a paragraph child by child, which costs the
 * square of its children (see `rebuildChildren`): each new element is built by
 * appending.
 */

const ELEMENT_NODE = 1;

/**
 * A copy of a paragraph holding one run of `text`, formatted like its first
 * run. Its paragraph properties, and any node that is not an element, stay as
 * they were; every other element (runs, fields, bookmarks) is dropped.
 */
function withText(doc: Document, paragraph: Element, text: string, keep = true): Element {
  const runProperties = firstRunProperties(paragraph);
  const out = paragraph.cloneNode(false) as Element;
  for (let child = paragraph.firstChild; child; child = child.nextSibling)
    if (child.nodeType !== ELEMENT_NODE || child.nodeName === 'w:pPr')
      out.appendChild(child.cloneNode(true));
  const { kept, old } = keep ? contentBeyondText(paragraph) : { kept: [], old: '' };
  // each kept element where its neighbours in the text still are, else where the edit starts
  const prefix = commonPrefix(old, text);
  const suffix = commonSuffix(old.slice(prefix), text.slice(prefix));
  const placedAt = (at: number): number =>
    at <= prefix ? at : old.length - at <= suffix ? text.length - (old.length - at) : prefix;
  let from = 0;
  for (const { element, at } of kept) {
    const to = placedAt(at);
    if (to > from) out.appendChild(textRun(doc, text.slice(from, to), runProperties, false));
    from = Math.max(from, to);
    out.appendChild(element);
  }
  if (from < text.length || !kept.length)
    out.appendChild(textRun(doc, text.slice(from), runProperties, false));
  return out;
}

/** How many characters `a` and `b` end with alike. */
function commonSuffix(a: string, b: string): number {
  let n = 0;
  while (n < a.length && n < b.length && a[a.length - 1 - n] === b[b.length - 1 - n]) n++;
  return n;
}

/** How many characters `a` and `b` start with alike. */
function commonPrefix(a: string, b: string): number {
  let n = 0;
  while (n < a.length && n < b.length && a[n] === b[n]) n++;
  return n;
}

async function save({ zip, verified, doc }: LoadedDocx): Promise<Buffer> {
  zip.file('word/document.xml', serialize(doc));
  return verified.write(zip);
}

export async function writeMergedDocx(
  origins: DocOrigin[],
  sources: { main: Buffer; branch: Buffer; base: Buffer },
  limits: Limits,
  items?: DocItemPlan,
  /** what the writer could not carry over, one sentence each, added to as it writes */
  notices: string[] = [],
  /** the draft's changes the document does not hold (docx/unmodelled.ts), added to as it writes */
  lost: string[] = [],
  /** faults Word would repair in the written document that none of the inputs had: the merge's self-check fails on them */
  faults: string[] = [],
): Promise<Buffer> {
  // the draft's new lists under numbers Main used for new lists of its own: renumbered first
  sources = { ...sources, branch: await withDraftListsRenumbered(sources, limits) };
  const mainPackage = readDocument(sources.main, limits);
  const zip = mainPackage.jszip();
  // what blocks, headers and notes from the other versions point at, carried into Main's package
  const carrier = new PartCarrier(zip, mainPackage, limits);
  const packages: Partial<Record<DocOrigin['side'], Package>> = { main: mainPackage };
  const notes = new NoteNumbers(items?.notes ?? [], firstNoteIds(mainPackage, limits));
  // The blocks taken from the draft and the starting point, as XML bytes, and
  // then Main: each version is read only when a merged block comes from it, and
  // its tree let go before the next is read, so one is held at a time.
  const taken = new Map<number, TakenBlock[]>();
  // cells of the draft's tables that go into Main's (DocOrigin.draftCells), as XML in its namespaces
  const draftCells = new Map<number, Array<{ at: [number, number]; xml: string }>>();
  let draftScope = '';
  const scopes = new Map<OtherSide, Map<string, string>>();
  for (const side of ['branch', 'base'] as const) {
    const cellsWanted = side === 'branch' && origins.some((origin) => origin.draftCells);
    if (!cellsWanted && !origins.some((origin) => origin.side === side)) continue;
    const version = await loadDocx(sources[side], limits);
    packages[side] = version.verified;
    const groups = bodyGroups(version.body);
    scopes.set(side, namespacesInScope(version.body));
    if (cellsWanted) {
      draftScope = [...namespacesInScope(version.body)]
        .map(([name, value]) => ` ${name}="${escapeAttribute(value)}"`)
        .join('');
      for (const [i, origin] of origins.entries()) {
        const wanted = origin.draftCells;
        if (!wanted) continue;
        const group = must(groups[wanted.index], 'a draft table is in the draft');
        const cells = visibleCells(group[group.length - 1]);
        draftCells.set(
          i,
          wanted.cells.map(([r, c]) => {
            const cell = must(cells[r]?.[c], 'a draft cell is in its table');
            carrier.carryElement(version.verified, DOCUMENT_PART, cell, DOCUMENT_PART);
            const xml = new XmlOut();
            writeNode(cell, xml);
            return { at: [r, c] as [number, number], xml: Buffer.concat(xml.take()).toString() };
          }),
        );
      }
    }
    for (const [i, origin] of origins.entries()) {
      if (origin.side !== side) continue;
      const elements = placed(version.doc, origin, groups);
      withoutBookmarks(elements, items?.bookmarksDropped?.get(i));
      for (const element of elements)
        carrier.carryElement(version.verified, DOCUMENT_PART, element, DOCUMENT_PART);
      notes.renumber(i, side, elements);
      taken.set(
        i,
        elements.map((element) => {
          const xml = new XmlOut();
          writeNode(element, xml);
          const bytes = Buffer.concat(xml.take());
          // after "<" and the element's name, where the namespaces Main lacks are declared
          const name = 1 + Buffer.byteLength(element.nodeName);
          return { side, head: bytes.subarray(0, name), rest: bytes.subarray(name) };
        }),
      );
    }
  }
  const out = await loadDocx(mainPackage, limits);
  const mainScope = namespacesInScope(out.body);
  const declarations = new Map(
    [...scopes].map(([side, scope]) => [side, Buffer.from(missingDeclarations(scope, mainScope))]),
  );
  const mainGroups = bodyGroups(out.body);
  const content = new XmlOut();
  // each block's elements together and in order, a joined paragraph's parts included
  const writeBlocks = (): void => {
    for (const [i, origin] of origins.entries()) {
      const parts = taken.get(i);
      if (parts)
        for (const part of parts)
          content.pushBytes([part.head, must(declarations.get(part.side), 'its scope'), part.rest]);
      else {
        const elements = placed(out.doc, origin, mainGroups);
        withoutBookmarks(elements, items?.bookmarksDropped?.get(i));
        const cells = draftCells.get(i);
        if (cells) withDraftCells(out.doc, elements[elements.length - 1], cells, draftScope);
        notes.renumber(i, 'main', elements);
        for (const element of elements) writeNode(element, content);
      }
    }
  };
  // Main's blocks give way to the merged ones, which go before the section properties
  const sectionProperties = childElements(out.body).find((child) => child.nodeName === 'w:sectPr');
  const replaced = new Set<Node>(mainGroups.flat());
  for (let child: Node | null = out.body.firstChild; child; child = child.nextSibling) {
    if (replaced.has(child)) continue;
    if (child === sectionProperties) writeBlocks();
    writeNode(child, content);
  }
  if (!sectionProperties) writeBlocks();
  let document = withBody(out.doc, out.body, content.take());
  if (items) {
    const versionOf = (side: DocOrigin['side']): Package =>
      (packages[side] ??= readDocument(sources[side], limits));
    if (items.headersFootersChanged)
      document = Buffer.from(
        withHeadersFooters(document.toString('utf8'), items.headersFooters, carrier, versionOf),
      );
    if (notes.active) writeNoteParts(zip, notes.entries, carrier, versionOf, limits);
    const pages = withPageSetup(
      document.toString('utf8'),
      zip,
      { base: versionOf('base'), main: mainPackage, branch: versionOf('branch') },
      limits,
    );
    document = Buffer.from(pages.xml);
    notices.push(...pages.notices);
  }
  carrier.flush();
  // each bookmark an id of its own: blocks from both sides may each have used one
  const numbered = uniqueBookmarkIds(document.toString('utf8'));
  if (numbered.length !== document.length || numbered !== document.toString('utf8'))
    document = Buffer.from(numbered);
  zip.file(DOCUMENT_PART, document);
  // what the engine does not model, merged part by part
  const parts = await mergeDocxParts({
    base: sources.base,
    main: sources.main,
    draft: sources.branch,
    written: await mainPackage.write(zip),
    limits,
  });
  const written = parts.buffer;
  lost.push(...parts.lost);
  if (parts.lost.length)
    notices.push(
      `Not everything the draft changed outside the text is in the merged document: ${parts.lost.join(' ')}`,
    );
  notices.push(
    ...repairNotices(
      [mainPackage, readDocument(sources.branch, limits), readDocument(sources.base, limits)],
      written,
      limits,
      faults,
    ),
  );
  return written;
}

const NUMBERING_PART = 'word/numbering.xml';

const text = (pkg: Package, name: string): string | undefined =>
  pkg.content(name)?.toString('utf8');

/**
 * The draft with its new lists renumbered where Main added another list or
 * list format under the same number, and every reference to them: both
 * sides' lists are then in the merged document (keyed-parts.ts). The draft
 * as given when there are none.
 */
async function withDraftListsRenumbered(
  sources: { main: Buffer; branch: Buffer; base: Buffer },
  limits: Limits,
): Promise<Buffer> {
  const [base, main, draft] = [sources.base, sources.main, sources.branch].map((bytes) =>
    readDocument(bytes, limits),
  );
  const change = listRenumbering({
    base: text(base, NUMBERING_PART),
    main: text(main, NUMBERING_PART),
    draft: text(draft, NUMBERING_PART),
  });
  if (!change) return sources.branch;
  const zip = draft.jszip();
  for (const name of draft.names) {
    if (!LIST_USERS.test(name)) continue;
    const xml = text(draft, name);
    if (xml !== undefined) zip.file(name, renumbered(name, xml, change));
  }
  return draft.write(zip);
}

const problemKey = (problem: PackageProblem): string => `${problem.where}\u0000${problem.message}`;

/**
 * What Word would repair in the written document that it would not in
 * Main's: a relationship or content type missing, a note or comment referred
 * to and not there, a section's header that is not one (common/validate.ts).
 */
function repairNotices(
  inputs: Package[],
  written: Buffer,
  limits: Limits,
  faults: string[],
): string[] {
  const before = new Set(inputs.flatMap((input) => validatePackage(input).map(problemKey)));
  // read as Main was read: the parts it verifies and the ones it carries as bytes
  const found = validatePackage(readDocument(written, limits)).filter(
    (problem) => !before.has(problemKey(problem)),
  );
  if (!found.length) return [];
  // the merge's self-check fails on them: the document is not written
  faults.push(...found.map((problem) => `${problem.where}: ${problem.message}`));
  return [
    `Word may repair this document on opening: ${found.map((problem) => `${problem.where}: ${problem.message}`).join('; ')}.`,
  ];
}

/**
 * The first id free for a note of each kind past Word's separators, which
 * Main's notes part keeps with their own ids: -1 and 0 in a document Word
 * saves today, 0 and 1 in an older one (the ninth review, not reached: a
 * draft's new footnote was written as 1, beside a separator numbered 1).
 */
function firstNoteIds(main: Package, limits: Limits): Record<NoteKind, number> {
  const paths = notePartPaths(documentRelationships(main, limits));
  const first = { footnote: 1, endnote: 1 };
  for (const kind of ['footnote', 'endnote'] as const) {
    const path = paths[kind];
    const root = path ? partRoot(main, path) : undefined;
    for (const note of root ? childElements(root) : [])
      if (SPECIAL_NOTE.test(note.getAttribute('w:type') ?? '')) {
        const id = Number(note.getAttribute('w:id'));
        if (Number.isInteger(id)) first[kind] = Math.max(first[kind], id + 1);
      }
  }
  return first;
}

/**
 * New ids for the references to notes, as blocks are written, and the note
 * each must point at. Only once a merged note comes from another version
 * than Main's: otherwise Main's notes part and ids stand.
 */
class NoteNumbers {
  readonly active: boolean;
  private readonly next: Record<NoteKind, number>;
  readonly entries: Array<{ kind: NoteKind; id: string; side: DocOrigin['side']; source: string }> =
    [];

  constructor(
    private readonly plan: NoteChoice[][],
    first: Record<NoteKind, number> = { footnote: 1, endnote: 1 },
  ) {
    this.next = { ...first };
    this.active = plan.some((notes) => notes.some((note) => note.side !== 'main'));
  }

  renumber(block: number, side: DocOrigin['side'], element: Element | Element[]): void {
    if (!this.active) return;
    const choices = this.plan[block] ?? [];
    let live = 0;
    for (const reference of noteReferences(element)) {
      const own = reference.element.getAttribute('w:id') ?? '';
      const choice = reference.live ? choices[live++] : undefined;
      const source =
        choice && choice.kind === reference.kind ? choice : { side, kind: reference.kind, id: own };
      const id = String(this.next[reference.kind]++);
      reference.element.setAttribute('w:id', id);
      this.entries.push({ kind: reference.kind, id, side: source.side, source: source.id });
    }
  }
}

const NOTE_ROOT: Record<NoteKind, string> = { footnote: 'w:footnotes', endnote: 'w:endnotes' };
const NOTE_ELEMENT: Record<NoteKind, string> = { footnote: 'w:footnote', endnote: 'w:endnote' };
const NOTE_CONTENT: Record<NoteKind, string> = {
  footnote: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
  endnote: 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
};

/** Main's notes parts, holding Word's separators and the notes the written references point at. */
function writeNoteParts(
  zip: JSZip,
  entries: NoteNumbers['entries'],
  carrier: PartCarrier,
  versionOf: (side: DocOrigin['side']) => Package,
  limits: Limits,
): void {
  const main = versionOf('main');
  // a notes part Main lacks is written in Main's form (the fifteenth review, must 2)
  const form = formOfPackage(main);
  const mainPaths = notePartPaths(documentRelationships(main, limits));
  const sources = new Map<string, { path?: string; root?: Element; notes: Map<string, Element> }>();
  const sourceOf = (side: DocOrigin['side'], kind: NoteKind) => {
    const key = `${side}:${kind}`;
    let found = sources.get(key);
    if (!found) {
      const pkg = versionOf(side);
      const path = notePartPaths(documentRelationships(pkg, limits))[kind];
      const root = path ? partRoot(pkg, path) : undefined;
      found = { path, root, notes: notesById(root) };
      sources.set(key, found);
    }
    return found;
  };
  for (const kind of ['footnote', 'endnote'] as const) {
    const wanted = entries.filter((entry) => entry.kind === kind);
    if (!wanted.length) continue;
    const path = mainPaths[kind] ?? `word/${kind}s.xml`;
    const root =
      (mainPaths[kind] ? partRoot(main, path) : undefined) ??
      new DOMParser().parseFromString(
        `<${NOTE_ROOT[kind]} xmlns:w="${WORD_MAIN[form]}" xmlns:r="${RELATIONSHIPS[form]}"/>`,
        'text/xml',
      ).documentElement;
    if (!root) continue;
    const doc = must(root.ownerDocument, 'a root is in its document');
    // Word's separators stay; the notes are the ones the references now point at
    for (const child of childElements(root))
      if (!SPECIAL_NOTE.test(child.getAttribute('w:type') ?? '')) root.removeChild(child);
    const scope = namespacesInScope(root);
    for (const entry of wanted) {
      const source = sourceOf(entry.side, kind);
      const note = source.notes.get(entry.source);
      let copy: Element;
      if (note && source.path) {
        copy = doc.importNode(note, true) as Element;
        if (source.root)
          for (const [name, value] of namespacesInScope(source.root))
            if (scope.get(name) !== value) copy.setAttribute(name, value);
        carrier.carryElement(versionOf(entry.side), source.path, copy, path);
      } else {
        copy = doc.createElement(NOTE_ELEMENT[kind]);
        copy.appendChild(wordElement(doc, 'p'));
      }
      copy.setAttribute('w:id', entry.id);
      root.appendChild(copy);
    }
    zip.file(path, serialize(doc));
    if (!mainPaths[kind]) {
      const type = relationshipType(form, NOTE_PARTS[kind]);
      carrier.addRelationship(DOCUMENT_PART, type, relativeTarget('word', path), false);
      carrier.addContentType(undefined, path, path, NOTE_CONTENT[kind]);
    }
  }
}

const PART_REFERENCE = /<w:(?:header|footer)Reference\b[^>]*\/>/g;

/**
 * The document with each section's header and footer references as merged:
 * the section's own references give way to the merged ones, each naming
 * the version's part (carried into Main's package when it is not Main's).
 */
function withHeadersFooters(
  xml: string,
  plan: DocItemPlan['headersFooters'],
  carrier: PartCarrier,
  versionOf: (side: DocOrigin['side']) => Package,
): string {
  const sections = new Set(plan.map((item) => item.section));
  // the prefix the document binds the relationships namespace to, of either form; where it binds
  // none, each reference declares the one of the document's form itself
  const root = /<(?:\w+:)?document\b[^>]*>/.exec(xml)?.[0] ?? '';
  const bound = [...relationshipPrefixes(root)][0];
  const relationshipId = (id: string): string =>
    bound === undefined
      ? `xmlns:r="${RELATIONSHIPS[formOfNamespace(/\bxmlns:w="([^"]*)"/.exec(root)?.[1])]}" r:id="${escapeAttribute(id)}"`
      : `${bound}:id="${escapeAttribute(id)}"`;
  let n = 0;
  return xml.replace(SECTION, (properties) => {
    n++;
    if (!sections.has(n) && !plan.length) return properties;
    const references = plan
      .filter((item) => item.section === n)
      .flatMap((item) => {
        const id =
          item.side === 'main'
            ? item.rel
            : carrier.carry(versionOf(item.side), DOCUMENT_PART, item.rel, DOCUMENT_PART);
        if (id === undefined) return [];
        const element = item.kind === 'header' ? 'w:headerReference' : 'w:footerReference';
        return [`<${element} w:type="${escapeAttribute(item.type)}" ${relationshipId(id)}/>`];
      })
      .join('');
    const open = /^<w:sectPr\b[^>]*?(\/?)>/.exec(properties);
    if (!open) return properties;
    const rest = open[1]
      ? '</w:sectPr>'
      : properties.slice(open[0].length).replace(PART_REFERENCE, '');
    const start = open[1] ? `${open[0].slice(0, -2)}>` : open[0];
    return `${start}${references}${rest}`;
  });
}

type OtherSide = 'branch' | 'base';

/** A block of the draft or the starting point written as XML, split after its element's name. */
interface TakenBlock {
  side: OtherSide;
  head: Buffer;
  rest: Buffer;
}

/**
 * A merged block's elements in its version. Text typed for it replaces the
 * whole block: one paragraph, with the properties of the one whose mark survives.
 */
function placed(doc: Document, origin: DocOrigin, groups: Element[][]): Element[] {
  const group = must(groups[origin.index], 'a merged block is in its version');
  const element = group[group.length - 1];
  if (origin.wordEdits && element.nodeName === 'w:p') {
    const { on, edits } = origin.wordEdits;
    // the draft's words laid on Main's runs; where the paragraph's XML will not take them
    // there, the combined text whole, in the first run's format
    return [withEdits(element, on, edits) ?? withText(doc, element, applyEdits(on, edits))];
  }
  return origin.customText !== undefined && element.nodeName === 'w:p'
    ? [withText(doc, element, origin.customText)]
    : group;
}

/** Main's table with some of its cells replaced by the draft's, given as XML in the draft's namespaces. */
function withDraftCells(
  doc: Document,
  table: Element,
  cells: Array<{ at: [number, number]; xml: string }>,
  scope: string,
): void {
  const grid = visibleCells(table);
  for (const { at, xml } of cells) {
    const wrapper = new DOMParser().parseFromString(`<x${scope}>${xml}</x>`, 'text/xml');
    const cell = childElements(must(wrapper.documentElement, 'the draft cell parses'))[0];
    const old = must(grid[at[0]]?.[at[1]], 'Main has the cell');
    must(old.parentNode, 'a cell is in a row').replaceChild(doc.importNode(cell, true), old);
  }
}

export interface ParagraphEdit {
  index: number;
  text: string;
  /** replace (default), insert a new paragraph after `index`, or delete it */
  op?: 'replace' | 'insertAfter' | 'delete';
}

/** Refuse an edit naming a paragraph the document does not have, or one that is a table. */
function checkParagraphEdit(edit: ParagraphEdit, elements: Element[]): void {
  const verb = { replace: 'change', insertAfter: 'insert after', delete: 'delete' }[
    edit.op ?? 'replace'
  ];
  const paragraph = (edit.index + 1).toLocaleString('en-US');
  const refuse = (why: string): InvalidEditError =>
    new InvalidEditError(`Cannot ${verb} paragraph ${paragraph}: ${why}.`);
  if (!Number.isInteger(edit.index)) throw refuse('a paragraph number is a whole number');
  const element = elements[edit.index];
  if (edit.index < 0 || !element)
    throw refuse(`the document has ${plural(elements.length, 'paragraph')}`);
  if (edit.op !== 'delete' && element.nodeName !== 'w:p')
    throw refuse('it is a table, and only the wording of paragraphs can be edited here');
}

/** In-browser edits: change paragraph wording in place, keeping formatting. */
export async function applyParagraphEdits(
  buf: Buffer,
  edits: ParagraphEdit[],
  options?: ReadOptions,
): Promise<Buffer> {
  return oneAtATime(async () => {
    const docx = await loadDocx(buf, limitsOf(options));
    const groups = bodyGroups(docx.body);
    const elements = groups.map((group) => group[group.length - 1]);
    for (const edit of edits) checkParagraphEdit(edit, elements);
    // each paragraph's state after its edits, in the order given, and what goes after it
    const blocks = new Map<Node, number>(elements.map((element, index) => [element, index]));
    // a joined paragraph's earlier parts, which an edit of it replaces too
    const parts = new Map<Node, number>(
      groups.flatMap((group, index) => group.slice(0, -1).map((part) => [part, index] as const)),
    );
    const current = new Map<number, Element>();
    const deleted = new Set<number>();
    const after = new Map<number, Element[]>();
    for (const edit of edits) {
      const element = current.get(edit.index) ?? elements[edit.index];
      if (edit.op === 'delete') deleted.add(edit.index);
      else if (edit.op === 'insertAfter') {
        // a later paragraph inserted after the same one goes nearer to it
        const list = after.get(edit.index) ?? [];
        // a new paragraph takes the format of the one before it, not its references
        list.push(withText(docx.doc, element, edit.text, false));
        after.set(edit.index, list);
      } else current.set(edit.index, withText(docx.doc, element, edit.text));
    }
    rebuildChildren(docx.body, (child) => {
      const part = parts.get(child);
      if (part !== undefined) return deleted.has(part) || current.has(part) ? [] : undefined;
      const index = blocks.get(child);
      if (index === undefined) return undefined;
      const own = deleted.has(index) ? [] : [current.get(index) ?? child.cloneNode(true)];
      return [...own, ...(after.get(index) ?? []).toReversed()];
    });
    return save(docx);
  });
}
