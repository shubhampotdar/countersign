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

function runText(run: Element): string {
  let text = '';
  for (const child of childElements(run)) {
    if (child.nodeName === 'w:t') text += child.textContent ?? '';
    else if (child.nodeName === 'w:tab') text += '\t';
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
function paragraphText(paragraph: Element): { text: string; runs: DocRun[] } {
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
    const text = runText(child);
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

function tableBlock(table: Element, index: number, text: TextCount): DocBlock {
  const visibleRows = childrenNamed(table, 'w:tr').filter((row) => !rowDeleted(row));
  const rows = visibleRows.map((row) =>
    childrenNamed(row, 'w:tc').map((cell) =>
      childrenNamed(cell, 'w:p')
        .map((paragraph) => paragraphText(paragraph).text)
        .join('\n'),
    ),
  );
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

function blockFromElement(element: Element, index: number, count: TextCount): DocBlock {
  if (element.nodeName === 'w:tbl') return tableBlock(element, index, count);
  const properties = childNamed(element, 'w:pPr');
  const style = attr(childNamed(properties, 'w:pStyle'), 'w:val');
  const { text, runs } = paragraphText(element);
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
export function modelFromBody(body: Element, limits: Limits = DEFAULT_LIMITS): DocModel {
  const text = new TextCount(limits);
  return { blocks: bodyBlocks(body).map((element, i) => blockFromElement(element, i, text)) };
}

export async function parseDocx(
  buf: Buffer | Uint8Array,
  options?: ReadOptions,
): Promise<DocModel> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const { body } = await loadDocx(buf, limits);
    return modelFromBody(body, limits);
  });
}
