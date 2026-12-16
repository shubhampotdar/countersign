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

/**
 * A table's rows, or a row's cells (`name` w:tr or w:tc): its children of
 * that name, and those inside a content control (w:sdt) or custom XML
 * (w:customXml) wrapped round them, in order. Word shows a wrapped row or
 * cell as any other.
 */
export function tablePartsNamed(element: Element, name: 'w:tr' | 'w:tc'): Element[] {
  const out: Element[] = [];
  for (const child of childElements(element)) {
    if (child.nodeName === name) out.push(child);
    else if (child.nodeName === 'w:customXml')
      for (const item of tablePartsNamed(child, name)) out.push(item);
    else if (child.nodeName === 'w:sdt') {
      const content = childNamed(child, 'w:sdtContent');
      if (content) for (const item of tablePartsNamed(content, name)) out.push(item);
    }
  }
  return out;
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

/** What a run holds that is its text (the new text replaces it), or a field the text shows the result of. */
const RUN_TEXT = new Set([
  'w:rPr',
  'w:t',
  'w:tab',
  'w:br',
  'w:cr',
  'w:noBreakHyphen',
  'w:softHyphen',
  'w:sym',
  'w:lastRenderedPageBreak',
  'w:fldChar',
  'w:instrText',
]);
/** Markers a paragraph holds outside runs, kept when its text is replaced. */
const KEPT_MARKERS = new Set([
  'w:bookmarkStart',
  'w:bookmarkEnd',
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:permStart',
  'w:permEnd',
]);
/** Content a reader no longer sees once tracked changes are accepted. */
const GONE_WHEN_ACCEPTED = new Set(['w:pPr', 'w:del', 'w:moveFrom']);

/**
 * What `paragraph` holds besides its text, in order, each with the offset in
 * the paragraph's text it stood at: each run's note or comment reference,
 * picture or object (in a run of its format), and bookmarks and comment
 * ranges. And the text as counted here (`old`), as the reader reads it.
 */
export function contentBeyondText(paragraph: Element): {
  kept: Array<{ element: Element; at: number }>;
  old: string;
} {
  const kept: Array<{ element: Element; at: number }> = [];
  let old = '';
  const pending = childElements(paragraph).toReversed();
  for (let element = pending.pop(); element; element = pending.pop()) {
    if (GONE_WHEN_ACCEPTED.has(element.nodeName)) continue;
    if (KEPT_MARKERS.has(element.nodeName)) {
      kept.push({ element: element.cloneNode(true) as Element, at: old.length });
      continue;
    }
    if (element.nodeName !== 'w:r') {
      // a wrapper (an insertion, a link, a smart tag): what is inside
      for (const item of childElements(element).toReversed()) pending.push(item);
      continue;
    }
    const properties = childElements(element).find((child) => child.nodeName === 'w:rPr');
    for (const child of childElements(element)) {
      if (RUN_TEXT.has(child.nodeName)) {
        old +=
          RUN_CHARACTERS[child.nodeName] ??
          (child.nodeName === 'w:t' ? (child.textContent ?? '') : '');
        continue;
      }
      const run = element.cloneNode(false) as Element;
      if (properties) run.appendChild(properties.cloneNode(true));
      run.appendChild(child.cloneNode(true));
      kept.push({ element: run, at: old.length });
    }
  }
  return { kept, old };
}

/** The characters the reader reads for a run's pieces other than w:t (parse.ts runText). */
const RUN_CHARACTERS: Record<string, string> = {
  'w:tab': '\t',
  'w:br': '\n',
  'w:cr': '\n',
  'w:noBreakHyphen': '-',
};
