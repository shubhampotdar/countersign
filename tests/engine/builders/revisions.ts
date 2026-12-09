/**
 * Word's "Reject All Changes", done on the XML of a redline: what was inserted
 * goes, what was deleted comes back. Accepting all changes needs no helper:
 * the engine's reader already reads a document as if they were accepted.
 */
import { DOMParser, XMLSerializer, type Element, type Node } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { wordElement } from '../../../src/engine/docx/word-xml';
import { must } from '../../helpers';

const DOCUMENT_PART = 'word/document.xml';

function elementsNamed(
  root: { getElementsByTagName(name: string): ArrayLike<Element> },
  name: string,
): Element[] {
  return Array.from(root.getElementsByTagName(name));
}

function remove(node: Node | null | undefined): void {
  node?.parentNode?.removeChild(node);
}

export async function rejectAll(file: Buffer): Promise<Buffer> {
  const zip = await JSZip.loadAsync(file);
  const xml = await must(zip.file(DOCUMENT_PART), DOCUMENT_PART).async('string');
  const doc = new DOMParser().parseFromString(xml, 'text/xml');
  for (const mark of elementsNamed(doc, 'w:ins')) {
    const holder = mark.parentNode;
    // an inserted row, an inserted paragraph (its mark was inserted), or inserted runs
    if (holder?.nodeName === 'w:trPr') remove(holder.parentNode);
    else if (holder?.nodeName === 'w:rPr' && holder.parentNode?.nodeName === 'w:pPr')
      remove(holder.parentNode.parentNode);
    else remove(mark);
  }
  for (const mark of elementsNamed(doc, 'w:del')) {
    const holder = mark.parentNode;
    if (!holder) continue;
    // a deleted row or paragraph mark loses its marker; deleted runs come back
    if (holder.nodeName !== 'w:trPr' && holder.nodeName !== 'w:rPr')
      while (mark.firstChild) holder.insertBefore(mark.firstChild, mark);
    remove(mark);
  }
  for (const deletedText of elementsNamed(doc, 'w:delText')) {
    const text = wordElement(doc, 't');
    text.setAttribute('xml:space', 'preserve');
    text.appendChild(doc.createTextNode(deletedText.textContent ?? ''));
    deletedText.parentNode?.replaceChild(text, deletedText);
  }
  for (const table of elementsNamed(doc, 'w:tbl'))
    if (!elementsNamed(table, 'w:tr').length) remove(table);
  zip.file(DOCUMENT_PART, new XMLSerializer().serializeToString(doc));
  return zip.generateAsync({ type: 'nodebuffer' });
}
