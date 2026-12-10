/**
 * Small helpers for WordprocessingML elements (w:p, w:r, w:t...), shared by
 * the reader, the writer and the redline export. Elements are found by their
 * prefixed name, which is how Word writes them.
 */
import { XMLSerializer, type Document, type Element, type Node } from '@xmldom/xmldom';
import { must } from '../common/must';

/** The XML node type of an element. */
const ELEMENT_NODE = 1;

function isElement(node: Node): node is Element {
  return node.nodeType === ELEMENT_NODE;
}

export function childElements(node: Node): Element[] {
  const out: Element[] = [];
  for (let child = node.firstChild; child; child = child.nextSibling)
    if (isElement(child)) out.push(child);
  return out;
}

/** The first child element with this (prefixed) name. */
export function childNamed(element: Element | undefined, name: string): Element | undefined {
  if (!element) return undefined;
  return childElements(element).find((child) => child.nodeName === name);
}

/** The child elements with this (prefixed) name. */
export function childrenNamed(element: Element, name: string): Element[] {
  return childElements(element).filter((child) => child.nodeName === name);
}

/** A new element in the WordprocessingML namespace, e.g. `wordElement(doc, 'r')` for <w:r>. */
export function wordElement(doc: Document, localName: string): Element {
  return doc.createElement(`w:${localName}`);
}

/** The run properties (<w:rPr>) of a paragraph's first run, which new text takes its look from. */
export function firstRunProperties(paragraph: Element): Element | undefined {
  return childNamed(childNamed(paragraph, 'w:r'), 'w:rPr');
}

/**
 * A run (<w:r>) holding `text`, with tabs and line breaks as Word stores them;
 * `deleted` writes the text as <w:delText> for use inside a tracked deletion.
 */
export function textRun(
  doc: Document,
  text: string,
  runProperties: Element | undefined,
  deleted: boolean,
): Element {
  const run = wordElement(doc, 'r');
  if (runProperties) run.appendChild(runProperties.cloneNode(true));
  for (const part of text.split(/(\t|\n)/)) {
    if (part === '\t') run.appendChild(wordElement(doc, 'tab'));
    else if (part === '\n') run.appendChild(wordElement(doc, 'br'));
    else if (part) {
      const textElement = wordElement(doc, deleted ? 'delText' : 't');
      textElement.setAttribute('xml:space', 'preserve');
      textElement.appendChild(doc.createTextNode(part));
      run.appendChild(textElement);
    }
  }
  return run;
}

/**
 * Put a new element in place of `parent`, a shallow copy of it whose children
 * are rebuilt: each child node is replaced by what `replacement` gives for it,
 * or kept (as a copy) when it gives nothing; then `trailing` is appended.
 * Returns the new element.
 *
 * The XML library reindexes a parent's whole child list on every insertion or
 * removal that is not at the end, so editing an element child by child costs
 * the square of its children: a body of 100,000 paragraphs, or a paragraph of
 * 250,000 runs, takes minutes. This makes only appends, so it is linear.
 */
export function rebuildChildren(
  parent: Element,
  replacement: (child: Node) => Node[] | undefined,
  trailing: Node[] = [],
): Element {
  const out = parent.cloneNode(false) as Element;
  for (let child = parent.firstChild; child; child = child.nextSibling) {
    const nodes = replacement(child);
    if (nodes) for (const node of nodes) out.appendChild(node);
    else out.appendChild(child.cloneNode(true));
  }
  for (const node of trailing) out.appendChild(node);
  must(parent.parentNode, 'a rebuilt element has a parent').replaceChild(out, parent);
  return out;
}

export function serialize(doc: Document): string {
  return new XMLSerializer().serializeToString(doc);
}
