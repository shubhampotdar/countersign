/**
 * What a document holds besides its body (C3): headers, footers, footnotes
 * and endnotes. Read with the body, compared as their own kinds, and merged
 * three ways one item at a time.
 *
 * A header or footer is keyed by its section (counted in order) and its type
 * ("default", "first", "even"). A footnote or endnote belongs to the
 * paragraph holding its reference: it is keyed by that paragraph, as the
 * paragraphs are aligned, and its place among the paragraph's notes.
 */
import { DOMParser, type Element } from '@xmldom/xmldom';
import { isInternalTarget } from '../common/relationships';
import type { ConflictLog } from '../common/conflicts';
import { plural } from '../common/text';
import { isRelationshipsNamespace, isRelationshipType } from '../common/namespaces';
import type { DocumentItemChanges, ItemChange } from '../items';
import type { MergeConflict } from '../types';
import type { Package } from '../common/archive';
import type { Limits } from '../common/limits';
import type { TextCount } from '../common/text-count';
import { folderOf, parseRelationships, resolveTarget } from '../xlsx/package';
import { childElements, childNamed } from './word-xml';

export type PartKind = 'header' | 'footer';
export type NoteKind = 'footnote' | 'endnote';
export type Version = 'base' | 'main' | 'branch';

export interface DocPartItem {
  /** "header:2:first" */
  key: string;
  kind: PartKind;
  /** 1-based, in the order the sections are in */
  section: number;
  /** "default", "first" or "even" */
  type: string;
  label: string;
  text: string;
  /** the relationship of the main part that names the header's or footer's part */
  rel: string;
}

export interface DocNoteItem {
  kind: NoteKind;
  /** its id in its own version's notes part */
  id: string;
  /** the block holding its reference */
  block: number;
  text: string;
}

export const DOCUMENT_RELS = 'word/_rels/document.xml.rels';
/** A notes part's relationship type, by its name in either form. */
export const NOTE_PARTS: Record<NoteKind, string> = { footnote: 'footnotes', endnote: 'endnotes' };
const DELETED = new Set(['w:del', 'w:moveFrom']);
/** Notes Word keeps for itself: the line above the notes, and its continuation. */
export const SPECIAL_NOTE = /^(separator|continuationSeparator|continuationNotice)$/;

export const REFERENCE: Record<NoteKind, string> = {
  footnote: 'w:footnoteReference',
  endnote: 'w:endnoteReference',
};

function stopSilently(level: 'warning' | 'error' | 'fatalError'): void {
  if (level !== 'warning') throw new Error('not well-formed');
}

/** A part's root element, or undefined when it is missing or not well-formed. */
export function partRoot(pkg: Package, path: string): Element | undefined {
  const text = pkg.text(path);
  if (!text) return undefined;
  try {
    return (
      new DOMParser({ onError: stopSilently }).parseFromString(text, 'text/xml').documentElement ??
      undefined
    );
  } catch {
    return undefined;
  }
}

/** The main part's relationships, by id, with each target as a part name. */
export function documentRelationships(
  pkg: Package,
  limits: Limits,
): Map<string, { type?: string; path: string; external: boolean }> {
  const text = pkg.text(DOCUMENT_RELS);
  const out = new Map<string, { type?: string; path: string; external: boolean }>();
  if (!text) return out;
  for (const rel of parseRelationships(text, limits.depth))
    out.set(rel.id, {
      type: rel.type,
      external: !isInternalTarget(rel.mode),
      path: !isInternalTarget(rel.mode)
        ? rel.target
        : resolveTarget(folderOf('word/document.xml'), rel.target),
    });
  return out;
}

/** The section properties of a body, in order: each paragraph's that ends a section, then the body's. */
export function sectionProperties(blocks: Element[], body: Element): Element[] {
  const out: Element[] = [];
  for (const block of blocks) {
    if (block.nodeName !== 'w:p') continue;
    const own = childNamed(childNamed(block, 'w:pPr'), 'w:sectPr');
    if (own) out.push(own);
  }
  const last = childElements(body).find((child) => child.nodeName === 'w:sectPr');
  if (last) out.push(last);
  return out;
}

const TYPE_WORDS: Record<string, string> = { first: ' (first page)', even: ' (even pages)' };

function partLabel(kind: PartKind, type: string, section: number, sections: number): string {
  const name = kind === 'header' ? 'Header' : 'Footer';
  return `${name}${TYPE_WORDS[type] ?? ''}${sections > 1 ? `, section ${section}` : ''}`;
}

/** The references of a block to notes, in document order, each with whether a reader sees it. */
export function noteReferences(
  block: Element | readonly Element[],
): Array<{ element: Element; kind: NoteKind; live: boolean }> {
  const out: Array<{ element: Element; kind: NoteKind; live: boolean }> = [];
  // still to visit, last first; a paragraph can hold many thousands of runs
  const pending: Array<{ element: Element; live: boolean }> = [];
  const visit = (parent: Element, live: boolean): void => {
    const children = childElements(parent);
    for (let i = children.length - 1; i >= 0; i--) pending.push({ element: children[i], live });
  };
  // a block's elements, the first popped first
  const parts = Array.isArray(block) ? (block as readonly Element[]) : [block as Element];
  for (let i = parts.length - 1; i >= 0; i--) pending.push({ element: parts[i], live: true });
  for (let entry = pending.pop(); entry; entry = pending.pop()) {
    const { element } = entry;
    const live = entry.live && !DELETED.has(element.nodeName);
    if (element.nodeName === REFERENCE.footnote) out.push({ element, kind: 'footnote', live });
    else if (element.nodeName === REFERENCE.endnote) out.push({ element, kind: 'endnote', live });
    else visit(element, live);
  }
  return out;
}

const idOf = (element: Element): string =>
  element.getAttribute('w:id') ?? element.getAttribute('id') ?? '';

/** A note part's notes by id, Word's own separators left out. */
export function notesById(root: Element | undefined): Map<string, Element> {
  const out = new Map<string, Element>();
  for (const note of root ? childElements(root) : []) {
    if (note.nodeName !== 'w:footnote' && note.nodeName !== 'w:endnote') continue;
    if (SPECIAL_NOTE.test(note.getAttribute('w:type') ?? '')) continue;
    out.set(idOf(note), note);
  }
  return out;
}

/** The parts a document's notes are in, by kind. */
export function notePartPaths(
  rels: ReturnType<typeof documentRelationships>,
): Partial<Record<NoteKind, string>> {
  const out: Partial<Record<NoteKind, string>> = {};
  for (const rel of rels.values())
    for (const kind of ['footnote', 'endnote'] as const)
      if (!rel.external && isRelationshipType(rel.type, NOTE_PARTS[kind])) out[kind] = rel.path;
  return out;
}

/** Headers, footers and notes of a document, read as its body is (changes accepted). */
export function readDocItems(
  pkg: Package,
  body: Element,
  groups: Element[][],
  limits: Limits,
  count: TextCount,
  textOf: (element: Element) => string,
): { headersFooters: DocPartItem[]; notes: DocNoteItem[] } {
  const rels = documentRelationships(pkg, limits);
  const headersFooters: DocPartItem[] = [];
  // every section break as written, a deleted one too, as the writer finds them
  const sections = sectionProperties(groups.flat(), body);
  const texts = new Map<string, string>();
  sections.forEach((properties, i) => {
    for (const reference of childElements(properties)) {
      const kind =
        reference.nodeName === 'w:headerReference'
          ? 'header'
          : reference.nodeName === 'w:footerReference'
            ? 'footer'
            : undefined;
      if (!kind) continue;
      const rel = relationshipId(reference) ?? '';
      const target = rels.get(rel);
      if (!target || target.external) continue;
      let text = texts.get(target.path);
      if (text === undefined) {
        const root = partRoot(pkg, target.path);
        text = root ? textOf(root) : '';
        count.add(text);
        texts.set(target.path, text);
      }
      const type = reference.getAttribute('w:type') || 'default';
      const section = i + 1;
      headersFooters.push({
        key: `${kind}:${section}:${type}`,
        kind,
        section,
        type,
        label: partLabel(kind, type, section, sections.length),
        text,
        rel,
      });
    }
  });
  const paths = notePartPaths(rels);
  const parts: Partial<Record<NoteKind, Map<string, Element>>> = {};
  for (const kind of ['footnote', 'endnote'] as const) {
    const path = paths[kind];
    if (path) parts[kind] = notesById(partRoot(pkg, path));
  }
  const notes: DocNoteItem[] = [];
  if (parts.footnote || parts.endnote)
    groups.forEach((group, i) => {
      for (const reference of noteReferences(group)) {
        if (!reference.live) continue;
        const id = idOf(reference.element);
        const note = parts[reference.kind]?.get(id);
        const text = note ? textOf(note).trim() : '';
        count.add(text);
        notes.push({ kind: reference.kind, id, block: i, text });
      }
    });
  return { headersFooters, notes };
}

// ---------------------------------------------------------------------------
// Keys

/** Each note of a model by key: its kind, the block it is in (moved by `blockMap`) and its place there. */
export function keyedNotes(
  notes: DocNoteItem[] | undefined,
  blockMap: (block: number) => number | undefined,
  unmapped: string,
): Map<string, DocNoteItem & { at: number; mapped: boolean }> {
  const out = new Map<string, DocNoteItem & { at: number; mapped: boolean }>();
  const seen = new Map<string, number>();
  for (const note of notes ?? []) {
    const block = blockMap(note.block);
    const where = block === undefined ? `${unmapped}${note.block}` : String(block);
    const ordinal = seen.get(`${note.kind}:${where}`) ?? 0;
    seen.set(`${note.kind}:${where}`, ordinal + 1);
    out.set(`${note.kind}:${where}:${ordinal}`, {
      ...note,
      at: block ?? note.block,
      mapped: block !== undefined,
    });
  }
  return out;
}

const NOTE_NAMES: Record<NoteKind, string> = { footnote: 'Footnote', endnote: 'Endnote' };

export function noteLabel(kind: NoteKind, block: number, ordinal: number): string {
  return `${NOTE_NAMES[kind]} ${ordinal + 1} in paragraph ${block + 1}`;
}

const ordinalOf = (key: string): number => Number(key.split(':').at(-1));

// ---------------------------------------------------------------------------
// Comparing

function itemChange<K extends ItemChange['kind']>(
  kind: K,
  key: string,
  label: string,
  before: string | null,
  after: string | null,
  extra: Partial<ItemChange<K>> = {},
): ItemChange<K> {
  const change = before === null ? 'added' : after === null ? 'removed' : 'changed';
  return { kind, key, label, change, before, after, ...extra };
}

/** Header, footer and note changes from `a` to `b`; `blockMap` takes `a`'s blocks to `b`'s. */
export function diffDocItems(
  a: { headersFooters?: DocPartItem[]; notes?: DocNoteItem[] },
  b: { headersFooters?: DocPartItem[]; notes?: DocNoteItem[] },
  blockMap: (block: number) => number | undefined,
): DocumentItemChanges {
  const headersFooters: ItemChange<PartKind>[] = [];
  const before = new Map((a.headersFooters ?? []).map((item) => [item.key, item]));
  const after = new Map((b.headersFooters ?? []).map((item) => [item.key, item]));
  for (const [key, item] of after) {
    const old = before.get(key);
    if (!old) headersFooters.push(itemChange(item.kind, key, item.label, null, item.text));
    else if (old.text !== item.text)
      headersFooters.push(itemChange(item.kind, key, item.label, old.text, item.text));
  }
  for (const [key, item] of before)
    if (!after.has(key))
      headersFooters.push(itemChange(item.kind, key, item.label, item.text, null));

  const notes: ItemChange<NoteKind>[] = [];
  const was = keyedNotes(a.notes, blockMap, 'gone');
  const is = keyedNotes(b.notes, (block) => block, 'gone');
  for (const [key, note] of is) {
    const old = was.get(key);
    const label = noteLabel(note.kind, note.block, ordinalOf(key));
    if (!old) notes.push(itemChange(note.kind, key, label, null, note.text, { block: note.block }));
    else if (old.text !== note.text)
      notes.push(itemChange(note.kind, key, label, old.text, note.text, { block: note.block }));
  }
  for (const [key, note] of was)
    if (!is.has(key))
      notes.push(
        itemChange(note.kind, key, noteLabel(note.kind, note.at, ordinalOf(key)), note.text, null, {
          block: note.at,
        }),
      );
  return { headersFooters, notes };
}

/** "1 header or footer, 2 notes changed", or undefined when nothing changed. */
export function summarizeDocItems(items: DocumentItemChanges): string | undefined {
  const parts: string[] = [];
  if (items.headersFooters.length)
    parts.push(plural(items.headersFooters.length, 'header or footer', 'headers and footers'));
  if (items.notes.length) parts.push(plural(items.notes.length, 'note'));
  return parts.length ? `${parts.join(', ')} changed` : undefined;
}

// ---------------------------------------------------------------------------
// Merging

interface Three<T> {
  base?: T;
  main?: T;
  branch?: T;
}

/** Which version an item comes from, or a conflict. */
function pick(three: Three<string>): Version | 'conflict' {
  if (three.main === three.branch) return 'main';
  if (three.base === three.main) return 'branch';
  if (three.base === three.branch) return 'main';
  return 'conflict';
}

const conflictVersion = (text: string | undefined): { exists: boolean; text: string } => ({
  exists: text !== undefined,
  text: text ?? '',
});

function itemConflict(
  key: string,
  label: string,
  what: string,
  texts: Three<string>,
): MergeConflict {
  const options = [
    { key: 'main', label: texts.main === undefined ? 'Remove it, as Main did' : 'Keep Main’s' },
    {
      key: 'branch',
      label: texts.branch === undefined ? 'Remove it, as the draft did' : 'Take the draft’s',
    },
  ];
  if (texts.base !== undefined) options.push({ key: 'base', label: 'Keep it as it was' });
  return {
    id: `item|${key}`,
    kind: 'item',
    sheet: '',
    location: key,
    label,
    description: `Both sides changed the ${what} ${label} differently.`,
    base: conflictVersion(texts.base),
    main: conflictVersion(texts.main),
    branch: conflictVersion(texts.branch),
    options,
    allowCustom: false,
  };
}

/** The header or footer the merged file has for each key, and the version it is taken from. */
export function mergeHeadersFooters(
  lists: Three<DocPartItem[]>,
  log: ConflictLog,
): Array<DocPartItem & { side: Version }> {
  const maps: Three<Map<string, DocPartItem>> = {};
  const keys: string[] = [];
  for (const version of ['main', 'branch', 'base'] as const) {
    maps[version] = new Map((lists[version] ?? []).map((item) => [item.key, item]));
    for (const item of lists[version] ?? []) if (!keys.includes(item.key)) keys.push(item.key);
  }
  const out: Array<DocPartItem & { side: Version }> = [];
  for (const key of keys) {
    const three: Three<DocPartItem> = {
      base: maps.base?.get(key),
      main: maps.main?.get(key),
      branch: maps.branch?.get(key),
    };
    const texts: Three<string> = {
      base: three.base?.text,
      main: three.main?.text,
      branch: three.branch?.text,
    };
    let from = pick(texts);
    if (from === 'conflict') {
      const shown = (three.main ?? three.branch ?? three.base) as DocPartItem;
      const what = shown.kind === 'header' ? 'header' : 'footer';
      from = log.decide(itemConflict(key, shown.label, what, texts), 'main') as Version;
    }
    const chosen = three[from];
    if (chosen) out.push({ ...chosen, side: from });
  }
  return out;
}

/** Where a merged note comes from. */
export interface NoteChoice {
  side: Version;
  kind: NoteKind;
  id: string;
}

/**
 * The notes of each merged block, in the order of the block's references a
 * reader sees: the block's own version's, except where only the other side
 * changed a note's text (or both did, as decided). A block whose versions
 * hold different numbers of notes keeps its own version's.
 */
export function mergeNotes(
  versions: Three<DocNoteItem[]>,
  merged: Array<{ side: Version; index: number; none?: boolean; counterparts: Three<number> }>,
  log: ConflictLog,
): { notes: NoteChoice[][]; items: DocNoteItem[] } {
  const byBlock: Three<Map<number, DocNoteItem[]>> = {};
  for (const version of ['base', 'main', 'branch'] as const) {
    const map = new Map<number, DocNoteItem[]>();
    for (const note of versions[version] ?? []) {
      const list = map.get(note.block);
      if (list) list.push(note);
      else map.set(note.block, [note]);
    }
    byBlock[version] = map;
  }
  const notes: NoteChoice[][] = [];
  const items: DocNoteItem[] = [];
  merged.forEach((block, i) => {
    const own = block.none ? [] : (byBlock[block.side]?.get(block.index) ?? []);
    const at = (version: Version): DocNoteItem[] | undefined => {
      const index = block.counterparts[version];
      return index === undefined ? undefined : (byBlock[version]?.get(index) ?? []);
    };
    const three: Three<DocNoteItem[]> = {
      base: at('base'),
      main: at('main'),
      branch: at('branch'),
    };
    const comparable = (['base', 'main', 'branch'] as const).every((version) => {
      const list = three[version];
      return (
        list === undefined ||
        (list.length === own.length && list.every((note, k) => note.kind === own[k].kind))
      );
    });
    const chosen = own.map((note, k): NoteChoice & { text: string } => {
      if (!comparable) return { side: block.side, kind: note.kind, id: note.id, text: note.text };
      const texts: Three<string> = {
        base: three.base?.[k]?.text,
        main: three.main?.[k]?.text,
        branch: three.branch?.[k]?.text,
      };
      let from: Version | 'conflict' = pick(texts);
      if (from === 'conflict') {
        const key = `${note.kind}:${i}:${k}`;
        from = log.decide(
          itemConflict(key, noteLabel(note.kind, i, k), note.kind, texts),
          'main',
        ) as Version;
      }
      // a version without this paragraph cannot give its note
      const source = three[from]?.[k] ?? (from === block.side ? note : undefined);
      return source
        ? {
            side: three[from]?.[k] ? from : block.side,
            kind: note.kind,
            id: source.id,
            text: source.text,
          }
        : { side: block.side, kind: note.kind, id: note.id, text: note.text };
    });
    notes.push(chosen.map(({ side, kind, id }) => ({ side, kind, id })));
    for (const note of chosen)
      items.push({ kind: note.kind, id: note.id, block: i, text: note.text });
  });
  return { notes, items };
}

/** An element's relationship id (`r:id`), under whatever prefix binds the relationships namespace of either form. */
export function relationshipId(element: Element): string | undefined {
  const { attributes } = element;
  for (let k = 0; k < attributes.length; k++) {
    const attribute = attributes.item(k);
    if (attribute?.localName === 'id' && isRelationshipsNamespace(attribute.namespaceURI))
      return attribute.value;
  }
  return undefined;
}
