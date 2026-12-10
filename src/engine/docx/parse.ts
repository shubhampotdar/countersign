/**
 * .docx -> flat list of blocks (paragraphs and tables) with plain text, the
 * paragraph style and simple run formatting. We never diff XML or runs (Word
 * re-splits runs on every save); we diff the visible text.
 */
import type JSZip from 'jszip';
import { DOMParser, type Document, type Element } from '@xmldom/xmldom';
import { Package, readPackage } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { DEFAULT_LIMITS, limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { TextCount } from '../common/text-count';
import { DOCUMENT_PART, documentSizeCheck } from './size-check';
import { childElements, childNamed, childrenNamed } from './word-xml';
import { oneAtATime } from '../common/one-at-a-time';
import { plural } from '../common/text';
import type { TrackedChanges } from '../items';
import { readDocItems, type DocNoteItem, type DocPartItem } from './items';

export interface DocRun {
  text: string;
  b?: boolean;
  i?: boolean;
  u?: boolean;
}

export interface DocBlock {
  index: number;
  kind: 'p' | 'table';
  text: string;
  style?: string;
  /** 0 = title, 1..6 = heading level */
  level?: number;
  numbered?: boolean;
  align?: string;
  runs?: DocRun[];
  rows?: string[][];
}

export interface DocModel {
  blocks: DocBlock[];
  /** tracked changes the document arrived with, which the model holds as if accepted; absent when none */
  tracked?: TrackedChanges;
  /** headers and footers, by section; absent when there are none */
  headersFooters?: DocPartItem[];
  /** footnotes and endnotes, in the order of their references; absent when there are none */
  notes?: DocNoteItem[];
  /** what the reader could not represent, for every diff and merge of the document to show */
  notices?: string[];
}

/** Characters of <w:t> text the reader put into the model, to hold against what the body has. */
interface Tally {
  chars: number;
}

export interface LoadedDocx {
  zip: JSZip;
  /** the verified package `zip` was made from, which writes it back (`Package.write`) */
  verified: Package;
  doc: Document;
  body: Element;
}

/** Elements whose content is not visible text: properties and field codes. */
const HIDDEN_ELEMENTS = new Set(['w:pPr', 'w:rPr', 'w:instrText', 'w:fldChar']);

/** Tracked deletions: read as if accepted, so their text is gone. */
const DELETED_ELEMENTS = new Set(['w:del', 'w:moveFrom']);

/** An attribute by its prefixed name, or by its local name as some writers omit the prefix. */
function attr(element: Element | undefined, name: string): string | undefined {
  if (!element) return undefined;
  return element.getAttribute(name) ?? element.getAttribute(name.replace(/^w:/, '')) ?? undefined;
}

/** Whether a toggle property such as <w:b/> or <w:b w:val="1"/> is on. */
function isOn(element: Element | undefined): boolean {
  if (!element) return false;
  const value = attr(element, 'w:val');
  return value === undefined || value === '' || !/^(0|false|off|none)$/i.test(value);
}

function runFormat(run: Element): Omit<DocRun, 'text'> {
  const properties = childNamed(run, 'w:rPr');
  const underline = childNamed(properties, 'w:u');
  return {
    b: isOn(childNamed(properties, 'w:b')) || undefined,
    i: isOn(childNamed(properties, 'w:i')) || undefined,
    u: (underline && attr(underline, 'w:val') !== 'none') || undefined,
  };
}

function runText(run: Element, tally?: Tally): string {
  let text = '';
  for (const child of childElements(run)) {
    if (child.nodeName === 'w:t') {
      const t = child.textContent ?? '';
      text += t;
      if (tally) tally.chars += t.length;
    } else if (child.nodeName === 'w:tab') text += '\t';
    else if (child.nodeName === 'w:br' || child.nodeName === 'w:cr') text += '\n';
    else if (child.nodeName === 'w:noBreakHyphen') text += '-';
  }
  return text;
}

/** Push elements onto a stack so that the first of them is popped first. */
function pushLastFirst(stack: Element[], elements: Element[]): void {
  for (let i = elements.length - 1; i >= 0; i--) stack.push(elements[i]);
}

/**
 * Visible text of a paragraph-like element, collecting runs with formatting.
 * The walk keeps its own stack, so however deep the elements nest it cannot
 * overflow the call stack.
 */
function paragraphText(paragraph: Element, tally?: Tally): { text: string; runs: DocRun[] } {
  const runs: DocRun[] = [];
  // children still to visit, last first
  const pending: Element[] = [];
  pushLastFirst(pending, childElements(paragraph));
  for (let child = pending.pop(); child; child = pending.pop()) {
    const name = child.nodeName;
    if (DELETED_ELEMENTS.has(name) || HIDDEN_ELEMENTS.has(name)) continue;
    if (name !== 'w:r') {
      // hyperlinks, insertions, content controls: their runs are visible
      pushLastFirst(pending, childElements(child));
      continue;
    }
    const format = runFormat(child);
    const text = runText(child, tally);
    if (!text) continue;
    const previous = runs.at(-1);
    const sameFormat =
      previous && previous.b === format.b && previous.i === format.i && previous.u === format.u;
    if (previous && sameFormat) previous.text += text;
    else runs.push({ text, ...format });
  }
  return { text: runs.map((run) => run.text).join(''), runs };
}

/** The text a reader sees in an element (a paragraph, or anything holding paragraphs), changes accepted. */
export function visibleText(element: Element): string {
  return paragraphText(element).text;
}

/** Packages read with the document profile, the only ones the document reader parses. */
const documentPackages = new WeakSet<Package>();

/** Read a document's package once: every limit on what it declares is checked here. */
export function readDocument(buf: Uint8Array, limits: Limits): Package {
  const pkg = readPackage(buf, limits, documentSizeCheck(limits));
  if (!pkg.has(DOCUMENT_PART))
    throw new InvalidFileError('wrong-kind', 'This file is not a Word document.');
  documentPackages.add(pkg);
  return pkg;
}

/** xmldom reports what it finds to this instead of the console; anything but a warning stops it. */
function stopSilently(level: 'warning' | 'error' | 'fatalError'): void {
  if (level !== 'warning') throw new Error('not well-formed');
}

/**
 * Open a document and parse its main part, from its verified package (or from
 * bytes, read here). The parser is given the text of the part the scan
 * checked, and its own messages, which can quote the file, are not passed on.
 */
export async function loadDocx(source: Uint8Array | Package, limits: Limits): Promise<LoadedDocx> {
  const pkg = source instanceof Package ? source : readDocument(source, limits);
  if (!documentPackages.has(pkg)) throw new Error('loadDocx needs a package read by readDocument');
  let doc: Document;
  try {
    doc = new DOMParser({ onError: stopSilently }).parseFromString(
      pkg.text(DOCUMENT_PART) ?? '',
      'text/xml',
    );
  } catch {
    throw new InvalidFileError(
      'damaged',
      'The document is damaged: its text is not well-formed XML.',
    );
  }
  const body = doc.getElementsByTagName('w:body')[0];
  if (!body) throw new InvalidFileError('damaged', 'The document is damaged: it has no body.');
  return { zip: pkg.jszip(), verified: pkg, doc, body };
}

/** Whether a properties element (<w:rPr>, <w:trPr>) records a tracked deletion of what it belongs to. */
function recordsDeletion(properties: Element | undefined): boolean {
  return !!properties && childElements(properties).some((k) => k.nodeName === 'w:del');
}

/** A table row whose row mark is a tracked deletion. */
function rowDeleted(row: Element): boolean {
  return recordsDeletion(childNamed(row, 'w:trPr'));
}

/**
 * A body element a reader no longer sees once changes are accepted: a
 * paragraph whose paragraph mark is a tracked deletion (it joins the next
 * one), or a table whose every row is a tracked deletion.
 */
function trackedAsDeleted(element: Element): boolean {
  if (element.nodeName === 'w:p')
    return recordsDeletion(childNamed(childNamed(element, 'w:pPr'), 'w:rPr'));
  if (element.nodeName !== 'w:tbl') return false;
  const rows = childrenNamed(element, 'w:tr');
  return rows.length > 0 && rows.every(rowDeleted);
}

/**
 * Top-level content elements of the body (paragraphs, tables, content controls).
 * Documents with tracked changes are read as if all changes were accepted, so
 * what is tracked as deleted is left out.
 */
export function bodyBlocks(body: Element): Element[] {
  return childElements(body).filter(
    (child) =>
      child.nodeName !== 'w:sectPr' &&
      child.nodeName !== 'w:bookmarkStart' &&
      child.nodeName !== 'w:bookmarkEnd' &&
      !trackedAsDeleted(child),
  );
}

/** A table's visible rows, each a list of its cells' text. */
function tableRows(table: Element, tally: Tally | undefined, depth: number): string[][] {
  return childrenNamed(table, 'w:tr')
    .filter((row) => !rowDeleted(row))
    .map((row) => childrenNamed(row, 'w:tc').map((cell) => cellText(cell, tally, depth)));
}

/**
 * A table cell's text, its content walked as the body's is: paragraphs, tables
 * nested in it (rows on lines, cells between bars), and the content of content
 * controls and custom XML around either, one line each.
 */
function cellText(cell: Element, tally: Tally | undefined, depth: number): string {
  const lines: string[] = [];
  const walk = (parent: Element, level: number): void => {
    for (const child of childElements(parent)) {
      const name = child.nodeName;
      if (name === 'w:tcPr' || DELETED_ELEMENTS.has(name) || HIDDEN_ELEMENTS.has(name)) continue;
      if (name === 'w:p') lines.push(paragraphText(child, tally).text);
      else if (name === 'w:tbl') {
        if (level >= depth)
          throw new InvalidFileError(
            'damaged',
            'The document is damaged: its tables nest too deeply.',
          );
        if (trackedAsDeleted(child)) continue;
        lines.push(
          tableRows(child, tally, depth - 1)
            .map((row) => row.join(' | '))
            .join('\n'),
        );
      } else if (name === 'w:sdt') {
        const content = childNamed(child, 'w:sdtContent');
        if (content) walk(content, level);
      } else if (
        name === 'w:customXml' ||
        name === 'w:smartTag' ||
        name === 'w:ins' ||
        name === 'w:moveTo'
      )
        walk(child, level);
      else {
        // anything else holding runs (bookmarks hold none)
        const text = paragraphText(child, tally).text;
        if (text) lines.push(text);
      }
    }
  };
  walk(cell, 0);
  return lines.join('\n');
}

function tableBlock(
  table: Element,
  index: number,
  text: TextCount,
  tally?: Tally,
  depth = MAX_TABLE_NESTING,
): DocBlock {
  const rows = tableRows(table, tally, depth);
  for (const row of rows) for (const cell of row) text.add(cell);
  const block: DocBlock = {
    index,
    kind: 'table',
    text: rows.map((row) => row.join(' | ')).join('\n'),
    rows,
  };
  text.add(block.text);
  return block;
}

function blockFromElement(
  element: Element,
  index: number,
  count: TextCount,
  tally?: Tally,
): DocBlock {
  if (element.nodeName === 'w:tbl') return tableBlock(element, index, count, tally);
  const properties = childNamed(element, 'w:pPr');
  const style = attr(childNamed(properties, 'w:pStyle'), 'w:val');
  const { text, runs } = paragraphText(element, tally);
  // the text, and the same text again in its runs
  count.add(text);
  count.add(text);
  const block: DocBlock = { index, kind: 'p', text, runs };
  if (style) block.style = style;
  const heading = style ? /^heading\s?(\d)$/i.exec(style) : null;
  if (heading) block.level = parseInt(heading[1], 10);
  else if (style && /^title$/i.test(style)) block.level = 0;
  if (childNamed(properties, 'w:numPr')) block.numbered = true;
  const alignment = attr(childNamed(properties, 'w:jc'), 'w:val');
  if (alignment) block.align = alignment;
  return block;
}

/** The model of a loaded document's body; throws `EngineLimitError` once its text passes `limits.text`. */
export function modelFromBody(
  body: Element,
  limits: Limits = DEFAULT_LIMITS,
  pkg?: Package,
): DocModel {
  const text = new TextCount(limits);
  const tally: Tally = { chars: 0 };
  const elements = bodyBlocks(body);
  const model: DocModel = {
    blocks: elements.map((element, i) => blockFromElement(element, i, text, tally)),
  };
  if (pkg) {
    const items = readDocItems(pkg, body, elements, limits, text, (element) =>
      cellText(element, undefined, MAX_TABLE_NESTING),
    );
    if (items.headersFooters.length) model.headersFooters = items.headersFooters;
    if (items.notes.length) model.notes = items.notes;
  }
  const tracked = trackedChanges(body);
  if (tracked) model.tracked = tracked;
  const notices = [unreadTextNotice(body, tally.chars), trackedChangesNotice(model)].filter(
    (notice): notice is string => !!notice,
  );
  if (notices.length) model.notices = notices;
  return model;
}

const INSERTIONS = ['w:ins', 'w:moveTo'];
const DELETIONS = ['w:del', 'w:moveFrom'];
const MAX_AUTHORS = 20;

/** The tracked insertions and deletions in a body, and who made them; undefined when there are none. */
export function trackedChanges(body: Element): TrackedChanges | undefined {
  let insertions = 0;
  let deletions = 0;
  const authors: string[] = [];
  // in document order, as a person meets them
  const pending: Element[] = [];
  pushLastFirst(pending, childElements(body));
  for (let element = pending.pop(); element; element = pending.pop()) {
    const name = element.nodeName;
    const inserted = INSERTIONS.includes(name);
    if (inserted || DELETIONS.includes(name)) {
      if (inserted) insertions++;
      else deletions++;
      const author = attr(element, 'w:author')?.trim();
      if (author && authors.length < MAX_AUTHORS && !authors.includes(author)) authors.push(author);
    }
    const children = childElements(element);
    for (let i = children.length - 1; i >= 0; i--) pending.push(children[i]);
  }
  return insertions || deletions ? { insertions, deletions, authors } : undefined;
}

/** One sentence on the tracked changes a document arrived with, or undefined when it has none. */
export function trackedChangesNotice(model: DocModel): string | undefined {
  const tracked = model.tracked;
  if (!tracked) return undefined;
  const counts = [
    tracked.insertions ? plural(tracked.insertions, 'insertion', 'insertions') : '',
    tracked.deletions ? plural(tracked.deletions, 'deletion', 'deletions') : '',
  ]
    .filter(Boolean)
    .join(' and ');
  const by = tracked.authors.length
    ? `, by ${tracked.authors.length > 3 ? `${tracked.authors.slice(0, 3).join(', ')} and others` : listOf(tracked.authors)}`
    : '';
  return `This document has tracked changes (${counts}${by}). They are compared and merged as if accepted; paragraphs written unchanged keep them as tracked changes.`;
}

/** "A", "A and B", "A, B and C" */
function listOf(items: string[]): string {
  return items.length < 2 ? items.join('') : `${items.slice(0, -1).join(', ')} and ${items.at(-1)}`;
}

/** Tables nested deeper than this in table cells are refused: Word itself stops well before. */
const MAX_TABLE_NESTING = 64;

/** Containers whose text the model does not hold, named for a person, by element. */
const UNREAD_CONTAINERS: Record<string, string> = {
  'w:txbxContent': 'text boxes',
  'w:drawing': 'drawings',
  'w:pict': 'drawings',
  'w:object': 'embedded objects',
  'w:fldData': 'fields',
};

/**
 * Every character of <w:t> text in the body that a reader sees (changes
 * accepted), counted apart from the reader: with what the model took in, it
 * shows text the model does not hold.
 */
export function bodyTextChars(body: Element): {
  chars: number;
  containers: Set<string>;
  sample: string;
} {
  let chars = 0;
  const containers = new Set<string>();
  let sample = '';
  const pending: Array<{ element: Element; container?: string }> = bodyBlocks(body).map(
    (element) => ({ element }),
  );
  for (let entry = pending.pop(); entry; entry = pending.pop()) {
    const { element, container } = entry;
    const name = element.nodeName;
    if (name === 'w:t') {
      const t = element.textContent ?? '';
      chars += t.length;
      if (container && t.trim()) {
        containers.add(container);
        sample ||= t.trim();
      }
      continue;
    }
    if (DELETED_ELEMENTS.has(name) || HIDDEN_ELEMENTS.has(name)) continue;
    if (name === 'w:tr' && rowDeleted(element)) continue;
    if (name === 'w:tbl' && trackedAsDeleted(element)) continue;
    for (const child of childElements(element))
      pending.push({ element: child, container: UNREAD_CONTAINERS[name] ?? container });
  }
  return { chars, containers, sample };
}

/** A notice when the body holds visible text the model does not, naming where it is. */
function unreadTextNotice(body: Element, read: number): string | undefined {
  const { chars, containers, sample } = bodyTextChars(body);
  if (chars <= read) return undefined;
  const where = containers.size ? ` in ${[...containers].join(' and ')}` : '';
  const quoted = sample
    ? `, such as “${sample.length > 40 ? `${sample.slice(0, 40)}…` : sample}”`
    : '';
  return `Some text${where} is not compared or merged: ${chars - read} characters${quoted}. Changes to it are not shown, and a merge keeps Main’s.`;
}

export async function parseDocx(
  buf: Buffer | Uint8Array,
  options?: ReadOptions,
): Promise<DocModel> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const { body, verified } = await loadDocx(buf, limits);
    return modelFromBody(body, limits, verified);
  });
}
