/**
 * Tracked-changes export: a standard Word redline of a document change request.
 * The result opens in Word with the changes as real revisions (w:ins / w:del,
 * author and date), so a lawyer can send it, review it, or accept/reject it.
 *   accept all -> the draft's text;  reject all -> the starting point's text.
 * The original paragraph XML is reused, and revision ids are unique. A wholly
 * inserted or deleted paragraph also marks its paragraph mark (or Word leaves
 * an empty paragraph behind); a wholly inserted or deleted table marks every
 * row and every paragraph in it. A table whose rows, cells and paragraphs
 * line up is redlined cell by cell; one whose shape changed is shown as the
 * old table deleted and the new one inserted.
 */
import type { Document, Element } from '@xmldom/xmldom';
import { limitsOf, type ReadOptions } from '../common/limits';
import { alignBlocks, wordSegments } from './diff';
import { bodyBlocks, loadDocx, modelFromBody, visibleText } from './parse';
import {
  childElements,
  childNamed,
  childrenNamed,
  cloneElement,
  firstRunProperties,
  serialize,
  textRun,
  wordElement,
} from './word-xml';

/** Revision ids start here, clear of ids the document may already use for its own revisions. */
const FIRST_REVISION_ID = 1000;

type Revision = 'ins' | 'del';

/** Creates revision elements (<w:ins>, <w:del>) with unique ids, one author and one date. */
class Revisions {
  private nextId = FIRST_REVISION_ID;
  private readonly when: string;

  constructor(
    private readonly doc: Document,
    private readonly author: string,
    date: Date,
  ) {
    // Word writes revision dates without milliseconds
    this.when = date.toISOString().replace(/\.\d+Z$/, 'Z');
  }

  create(kind: Revision): Element {
    const element = wordElement(this.doc, kind);
    element.setAttribute('w:id', String(this.nextId++));
    element.setAttribute('w:author', this.author);
    element.setAttribute('w:date', this.when);
    return element;
  }

  /** Mark the paragraph mark itself as inserted or deleted (needed for whole-paragraph revisions). */
  markParagraph(paragraph: Element, kind: Revision): void {
    let paragraphProperties = childNamed(paragraph, 'w:pPr');
    if (!paragraphProperties) {
      paragraphProperties = wordElement(this.doc, 'pPr');
      paragraph.insertBefore(paragraphProperties, paragraph.firstChild);
    }
    let markProperties = childNamed(paragraphProperties, 'w:rPr');
    if (!markProperties) {
      markProperties = wordElement(this.doc, 'rPr');
      paragraphProperties.appendChild(markProperties);
    }
    markProperties.appendChild(this.create(kind));
  }

  /** Mark a table row as inserted or deleted; the paragraphs in its cells are marked on their own. */
  markRow(row: Element, kind: Revision): void {
    let properties = childNamed(row, 'w:trPr');
    if (!properties) {
      properties = wordElement(this.doc, 'trPr');
      // row properties come first in a row, after any table property exceptions
      const exceptions = childNamed(row, 'w:tblPrEx');
      row.insertBefore(properties, exceptions ? exceptions.nextSibling : row.firstChild);
    }
    properties.appendChild(this.create(kind));
  }

  /** Mark everything in a block as inserted or deleted: every paragraph, and every table row. */
  markWhole(element: Element, kind: Revision): void {
    const paragraphs =
      element.nodeName === 'w:p' ? [element] : Array.from(element.getElementsByTagName('w:p'));
    for (const paragraph of paragraphs) {
      this.wrapRuns(paragraph, kind);
      this.markParagraph(paragraph, kind);
    }
    for (const row of Array.from(element.getElementsByTagName('w:tr'))) this.markRow(row, kind);
  }

  /** Wrap every run of a paragraph in a revision element. */
  wrapRuns(paragraph: Element, kind: Revision): void {
    const runs = childElements(paragraph).filter(
      (child) => child.nodeName === 'w:r' || child.nodeName === 'w:hyperlink',
    );
    for (const run of runs) {
      const wrap = this.create(kind);
      paragraph.insertBefore(wrap, run);
      paragraph.removeChild(run);
      if (kind === 'del') this.toDeletedText(run);
      wrap.appendChild(run);
    }
  }

  /** Text inside a deletion is <w:delText>, not <w:t>. */
  private toDeletedText(run: Element): void {
    for (const text of Array.from(run.getElementsByTagName('w:t'))) {
      const deletedText = wordElement(this.doc, 'delText');
      deletedText.setAttribute('xml:space', 'preserve');
      deletedText.appendChild(this.doc.createTextNode(text.textContent ?? ''));
      text.parentNode?.replaceChild(deletedText, text);
    }
  }

  /** The paragraph rewritten as word-level revisions from `before` to `after`, keeping its properties. */
  rewordParagraph(paragraph: Element, before: string, after: string): Element {
    const element = cloneElement(paragraph);
    const runProperties = firstRunProperties(element);
    for (const child of childElements(element))
      if (child.nodeName !== 'w:pPr') element.removeChild(child);
    for (const segment of wordSegments(before, after)) {
      if (segment.op === 'eq') {
        element.appendChild(textRun(this.doc, segment.text, runProperties, false));
        continue;
      }
      const wrap = this.create(segment.op);
      wrap.appendChild(textRun(this.doc, segment.text, runProperties, segment.op === 'del'));
      element.appendChild(wrap);
    }
    return element;
  }
}

/** What a table cell holds that a reader sees: its paragraphs, nested tables and content controls. */
function cellContent(cell: Element): Element[] {
  return childElements(cell).filter((child) => /^w:(p|tbl|sdt)$/.test(child.nodeName));
}

/**
 * The paragraphs of two tables paired cell by cell, when both have the same
 * rows, the same cells in each row and the same content in each cell, apart
 * from the wording of paragraphs; null when the shape changed.
 */
function pairedParagraphs(before: Element, after: Element): Array<[Element, Element]> | null {
  const beforeRows = childrenNamed(before, 'w:tr');
  const afterRows = childrenNamed(after, 'w:tr');
  if (beforeRows.length !== afterRows.length) return null;
  const pairs: Array<[Element, Element]> = [];
  for (const [r, beforeRow] of beforeRows.entries()) {
    const beforeCells = childrenNamed(beforeRow, 'w:tc');
    const afterCells = childrenNamed(afterRows[r], 'w:tc');
    if (beforeCells.length !== afterCells.length) return null;
    for (const [c, beforeCell] of beforeCells.entries()) {
      const beforeContent = cellContent(beforeCell);
      const afterContent = cellContent(afterCells[c]);
      if (beforeContent.length !== afterContent.length) return null;
      for (const [i, element] of beforeContent.entries()) {
        const counterpart = afterContent[i];
        if (element.nodeName !== counterpart.nodeName) return null;
        if (element.nodeName === 'w:p') pairs.push([element, counterpart]);
        else if (visibleText(element) !== visibleText(counterpart)) return null;
      }
    }
  }
  return pairs;
}

/** A block of the starting point or of the draft, with its text as the reader sees it. */
interface Block {
  element: Element;
  text: string;
}

/** The redline of one aligned pair of blocks: what goes into the body in its place. */
function redlineBlock(
  revisions: Revisions,
  doc: Document,
  before: Block | undefined,
  after: Block | undefined,
): Element[] {
  const deleted = (block: Block): Element => {
    const element = doc.importNode(block.element, true);
    revisions.markWhole(element, 'del');
    return element;
  };
  const inserted = (block: Block): Element => {
    const element = cloneElement(block.element);
    revisions.markWhole(element, 'ins');
    return element;
  };
  if (!after) return before ? [deleted(before)] : [];
  if (!before) return [inserted(after)];
  if (before.text === after.text) return [cloneElement(after.element)];
  const kind = after.element.nodeName;
  if (kind !== before.element.nodeName) return [deleted(before), inserted(after)];
  if (kind === 'w:p') return [revisions.rewordParagraph(after.element, before.text, after.text)];
  if (kind === 'w:tbl') {
    const table = cloneElement(after.element);
    const pairs = pairedParagraphs(before.element, table);
    if (pairs) {
      for (const [old, current] of pairs) {
        const oldText = visibleText(old);
        const newText = visibleText(current);
        if (oldText === newText) continue;
        current.parentNode?.replaceChild(
          revisions.rewordParagraph(current, oldText, newText),
          current,
        );
      }
      return [table];
    }
  }
  return [deleted(before), inserted(after)];
}

export async function redlineDocx(
  base: Buffer,
  head: Buffer,
  author: string,
  date: Date,
  options?: ReadOptions,
): Promise<Buffer> {
  const limits = limitsOf(options);
  // each file is read once: the models come from the trees, before the head's is changed
  const out = await loadDocx(head, limits);
  const baseDocx = await loadDocx(base, limits);
  const baseModel = modelFromBody(baseDocx.body, limits);
  const headModel = modelFromBody(out.body, limits);
  const { doc } = out;
  const headElements = bodyBlocks(out.body);
  const baseElements = bodyBlocks(baseDocx.body);
  const revisions = new Revisions(doc, author, date);

  const fresh: Element[] = [];
  for (const pair of alignBlocks(baseModel, headModel)) {
    const before =
      pair.a === null
        ? undefined
        : { element: baseElements[pair.a], text: baseModel.blocks[pair.a].text };
    const after =
      pair.b === null
        ? undefined
        : { element: headElements[pair.b], text: headModel.blocks[pair.b].text };
    fresh.push(...redlineBlock(revisions, doc, before, after));
  }
  const sectionProperties = childElements(out.body).find((child) => child.nodeName === 'w:sectPr');
  for (const element of headElements) out.body.removeChild(element);
  for (const element of fresh) out.body.insertBefore(element, sectionProperties ?? null);
  out.zip.file('word/document.xml', serialize(doc));
  return out.zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
