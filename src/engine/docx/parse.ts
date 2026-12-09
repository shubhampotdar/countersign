/**
 * .docx -> flat list of blocks (paragraphs and tables) with plain text, the
 * paragraph style and simple run formatting. We never diff XML or runs (Word
 * re-splits runs on every save); we diff the visible text.
 */
import type JSZip from 'jszip';
import { DOMParser, type Document, type Element } from '@xmldom/xmldom';
import { openArchive } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { DOCUMENT_PART, documentSizeCheck } from './size-check';
import { childElements, childNamed } from './word-xml';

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

/** Visible text of a paragraph-like element, collecting runs with formatting. */
function paragraphText(paragraph: Element): { text: string; runs: DocRun[] } {
  const runs: DocRun[] = [];
  const walk = (node: Element): void => {
    for (const child of childElements(node)) {
      const name = child.nodeName;
      if (DELETED_ELEMENTS.has(name) || HIDDEN_ELEMENTS.has(name)) continue;
      if (name !== 'w:r') {
        // hyperlinks, insertions, content controls: their runs are visible
        walk(child);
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
  };
  walk(paragraph);
  return { text: runs.map((run) => run.text).join(''), runs };
}

/** Open a document and parse its main part, once the archive and its paragraphs are within the limits. */
export async function loadDocx(buf: Buffer | Uint8Array, limits: Limits): Promise<LoadedDocx> {
  const zip = await openArchive(buf, limits, documentSizeCheck(limits));
  const xml = await zip.file(DOCUMENT_PART)?.async('string');
  if (xml === undefined)
    throw new InvalidFileError('wrong-kind', 'This file is not a Word document.');
  let doc: Document;
  try {
    doc = new DOMParser().parseFromString(xml, 'text/xml');
  } catch (error) {
    throw new InvalidFileError(
      'damaged',
      'The document is damaged: its text is not well-formed XML.',
      {
        cause: error,
      },
    );
  }
  const body = doc.getElementsByTagName('w:body')[0];
  if (!body) throw new InvalidFileError('damaged', 'The document is damaged: it has no body.');
  return { zip, doc, body };
}

/** A paragraph whose paragraph mark is a tracked deletion: it is merged into the next one. */
function markDeleted(element: Element): boolean {
  if (element.nodeName !== 'w:p') return false;
  const markProperties = childNamed(childNamed(element, 'w:pPr'), 'w:rPr');
  return !!markProperties && childElements(markProperties).some((k) => k.nodeName === 'w:del');
}

/**
 * Top-level content elements of the body (paragraphs, tables, content controls).
 * Documents with tracked changes are read as if all changes were accepted, so a
 * paragraph whose paragraph mark is a tracked deletion is left out.
 */
export function bodyBlocks(body: Element): Element[] {
  return childElements(body).filter(
    (child) =>
      child.nodeName !== 'w:sectPr' &&
      child.nodeName !== 'w:bookmarkStart' &&
      child.nodeName !== 'w:bookmarkEnd' &&
      !markDeleted(child),
  );
}

function childrenNamed(element: Element, name: string): Element[] {
  return childElements(element).filter((child) => child.nodeName === name);
}

function tableBlock(table: Element, index: number): DocBlock {
  const rows = childrenNamed(table, 'w:tr').map((row) =>
    childrenNamed(row, 'w:tc').map((cell) =>
      childrenNamed(cell, 'w:p')
        .map((paragraph) => paragraphText(paragraph).text)
        .join('\n'),
    ),
  );
  return { index, kind: 'table', text: rows.map((row) => row.join(' | ')).join('\n'), rows };
}

function blockFromElement(element: Element, index: number): DocBlock {
  if (element.nodeName === 'w:tbl') return tableBlock(element, index);
  const properties = childNamed(element, 'w:pPr');
  const style = attr(childNamed(properties, 'w:pStyle'), 'w:val');
  const { text, runs } = paragraphText(element);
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

export async function parseDocx(
  buf: Buffer | Uint8Array,
  options?: ReadOptions,
): Promise<DocModel> {
  const { body } = await loadDocx(buf, limitsOf(options));
  return { blocks: bodyBlocks(body).map((element, i) => blockFromElement(element, i)) };
}
