/**
 * Writing documents: start from Main's .docx and rebuild the body from the
 * original paragraph XML of whichever side each paragraph came from, so
 * formatting, numbering and styles survive. Only paragraphs whose wording was
 * typed during conflict resolution get new runs (copying the first run's format).
 */
import type JSZip from 'jszip';
import type { Document, Element } from '@xmldom/xmldom';
import { InvalidEditError } from '../common/errors';
import { limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { plural } from '../common/text';
import type { DocOrigin } from './merge';
import { bodyBlocks, loadDocx } from './parse';
import { childElements, cloneElement, firstRunProperties, serialize, textRun } from './word-xml';

/** Replace a paragraph's runs with one run of `text`, formatted like its first run. */
function setParagraphText(doc: Document, paragraph: Element, text: string): void {
  const runProperties = firstRunProperties(paragraph);
  for (const child of childElements(paragraph))
    if (child.nodeName !== 'w:pPr') paragraph.removeChild(child);
  paragraph.appendChild(textRun(doc, text, runProperties, false));
}

async function save(zip: JSZip, doc: Document): Promise<Buffer> {
  zip.file('word/document.xml', serialize(doc));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

export async function writeMergedDocx(
  origins: DocOrigin[],
  sources: { main: Buffer; branch: Buffer; base: Buffer },
  limits: Limits,
): Promise<Buffer> {
  const out = await loadDocx(sources.main, limits);
  const branch = await loadDocx(sources.branch, limits);
  const base = await loadDocx(sources.base, limits);
  const elements = {
    main: bodyBlocks(out.body),
    branch: bodyBlocks(branch.body),
    base: bodyBlocks(base.body),
  };
  const sectionProperties = childElements(out.body).find((child) => child.nodeName === 'w:sectPr');
  const fresh = origins.map((origin) => {
    const source = elements[origin.side][origin.index];
    const element =
      origin.side === 'main' ? cloneElement(source) : out.doc.importNode(source, true);
    if (origin.customText !== undefined && element.nodeName === 'w:p')
      setParagraphText(out.doc, element, origin.customText);
    return element;
  });
  for (const element of elements.main) out.body.removeChild(element);
  for (const element of fresh) out.body.insertBefore(element, sectionProperties ?? null);
  return save(out.zip, out.doc);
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
  const docx = await loadDocx(buf, limitsOf(options));
  const elements = bodyBlocks(docx.body);
  for (const edit of edits) checkParagraphEdit(edit, elements);
  // apply from the bottom so indices stay valid
  const bottomUp = [...edits];
  bottomUp.sort((x, y) => y.index - x.index);
  for (const edit of bottomUp) {
    const element = elements[edit.index];
    if (edit.op === 'delete') {
      docx.body.removeChild(element);
      continue;
    }
    if (edit.op === 'insertAfter') {
      const copy = cloneElement(element);
      setParagraphText(docx.doc, copy, edit.text);
      docx.body.insertBefore(copy, element.nextSibling);
    } else setParagraphText(docx.doc, element, edit.text);
  }
  return save(docx.zip, docx.doc);
}
