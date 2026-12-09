/**
 * Tracked-changes export: a standard Word redline of a document change request.
 * The result opens in Word with the changes as real revisions (w:ins / w:del,
 * author and date), so a lawyer can send it, review it, or accept/reject it.
 *   accept all -> the draft's text;  reject all -> the starting point's text.
 * The original paragraph XML is reused, a wholly inserted or deleted paragraph
 * also marks its paragraph mark (or Word leaves an empty paragraph behind),
 * and revision ids are unique.
 */
import type { Document, Element } from '@xmldom/xmldom';
import { limitsOf, type ReadOptions } from '../common/limits';
import { alignBlocks, wordSegments } from './diff';
import { bodyBlocks, loadDocx, parseDocx } from './parse';
import {
  childElements,
  childNamed,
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

export async function redlineDocx(
  base: Buffer,
  head: Buffer,
  author: string,
  date: Date,
  options?: ReadOptions,
): Promise<Buffer> {
  const limits = limitsOf(options);
  const out = await loadDocx(head, limits);
  const baseDocx = await loadDocx(base, limits);
  const [baseModel, headModel] = await Promise.all([
    parseDocx(base, { limits }),
    parseDocx(head, { limits }),
  ]);
  const { doc } = out;
  const headElements = bodyBlocks(out.body);
  const baseElements = bodyBlocks(baseDocx.body);
  const revisions = new Revisions(doc, author, date);

  const fresh: Element[] = [];
  for (const pair of alignBlocks(baseModel, headModel)) {
    if (pair.a !== null && pair.b !== null) {
      const headElement = headElements[pair.b];
      const before = baseModel.blocks[pair.a].text;
      const after = headModel.blocks[pair.b].text;
      if (before === after || headElement.nodeName !== 'w:p') fresh.push(cloneElement(headElement));
      else fresh.push(revisions.rewordParagraph(headElement, before, after));
    } else if (pair.b !== null) {
      const element = cloneElement(headElements[pair.b]);
      if (element.nodeName === 'w:p') {
        revisions.wrapRuns(element, 'ins');
        revisions.markParagraph(element, 'ins');
      }
      fresh.push(element);
    } else {
      // only paragraphs are shown as deleted; a deleted table is left out
      const element = doc.importNode(baseElements[pair.a], true);
      if (element.nodeName === 'w:p') {
        revisions.wrapRuns(element, 'del');
        revisions.markParagraph(element, 'del');
        fresh.push(element);
      }
    }
  }
  const sectionProperties = childElements(out.body).find((child) => child.nodeName === 'w:sectPr');
  for (const element of headElements) out.body.removeChild(element);
  for (const element of fresh) out.body.insertBefore(element, sectionProperties ?? null);
  out.zip.file('word/document.xml', serialize(doc));
  return out.zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
