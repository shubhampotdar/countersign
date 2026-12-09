/**
 * Small helpers for WordprocessingML elements (w:p, w:r, w:t...), shared by
 * the reader, the writer and the redline export. Elements are found by their
 * prefixed name, which is how Word writes them.
 */
import { XMLSerializer, type Document, type Element, type Node } from '@xmldom/xmldom';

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

/** A deep copy of an element of the same document. */
export function cloneElement(element: Element): Element {
  // cloning an element yields an element; the DOM types only promise a node
  return element.cloneNode(true) as Element;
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

export function serialize(doc: Document): string {
  return new XMLSerializer().serializeToString(doc);
}
