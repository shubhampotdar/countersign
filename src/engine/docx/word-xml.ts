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

/** A stretch of a paragraph's text as the reader reads it: a w:t's text, or one character of a tab or break. */
interface TextPiece {
  start: number;
  length: number;
  /** the w:t whose text this is; undefined for a tab, break or other one-character element */
  text?: Element;
}

/**
 * A copy of `paragraph` with `edits` (places in its text as the reader reads
 * it, in order and apart) laid on its own runs: each edit's characters
 * removed from the w:t elements that hold them, and its new text put in the
 * run where the edit starts, so it takes that run's formatting. Every other
 * run, note reference, picture, bookmark and comment range stays as it was.
 * Undefined, for the caller to write the text whole, where the paragraph's
 * text is not `expected`, an edit's new text holds a tab or line break, or an
 * edit would cross anything but plain text (a tab, a break, a reference, a
 * bookmark).
 */
export function withEdits(
  paragraph: Element,
  expected: string,
  edits: ReadonlyArray<{ from: number; to: number; text: string }>,
): Element | undefined {
  const out = paragraph.cloneNode(true) as Element;
  const pieces: TextPiece[] = [];
  const markers: number[] = [];
  let length = 0;
  let read = '';
  const pending = childElements(out).toReversed();
  for (let element = pending.pop(); element; element = pending.pop()) {
    if (GONE_WHEN_ACCEPTED.has(element.nodeName)) continue;
    if (KEPT_MARKERS.has(element.nodeName)) {
      markers.push(length);
      continue;
    }
    if (element.nodeName !== 'w:r') {
      for (const item of childElements(element).toReversed()) pending.push(item);
      continue;
    }
    for (const child of childElements(element)) {
      if (!RUN_TEXT.has(child.nodeName)) {
        markers.push(length);
        continue;
      }
      if (child.nodeName === 'w:t') {
        const value = child.textContent ?? '';
        pieces.push({ start: length, length: value.length, text: child });
        length += value.length;
        read += value;
      } else if (RUN_CHARACTERS[child.nodeName]) {
        pieces.push({ start: length, length: 1 });
        length += 1;
        read += RUN_CHARACTERS[child.nodeName];
      }
    }
  }
  if (read !== expected) return undefined;
  const values = new Map(pieces.map((piece) => [piece, piece.text?.textContent ?? '']));
  for (const edit of edits.toReversed()) {
    if (/[\t\n]/.test(edit.text)) return undefined;
    if (markers.some((at) => at > edit.from && at < edit.to)) return undefined;
    const touched = pieces.filter(
      (piece) => piece.start < edit.to && piece.start + piece.length > edit.from,
    );
    if (touched.some((piece) => !piece.text)) return undefined;
    // the new text goes in the run holding the edit's first character, else the one just before
    const host =
      touched[0] ??
      pieces.findLast((piece) => piece.text && piece.start + piece.length === edit.from) ??
      pieces.find((piece) => piece.text && piece.start === edit.from);
    if (!host?.text) return undefined;
    for (const piece of touched) {
      const value = must(values.get(piece), 'a piece has its text');
      const cutFrom = Math.max(edit.from - piece.start, 0);
      const cutTo = Math.min(edit.to - piece.start, piece.length);
      values.set(piece, value.slice(0, cutFrom) + value.slice(cutTo));
    }
    const value = must(values.get(host), 'the host has its text');
    const at = Math.min(Math.max(edit.from - host.start, 0), value.length);
    values.set(host, value.slice(0, at) + edit.text + value.slice(at));
  }
  const doc = must(out.ownerDocument, 'a paragraph has its document');
  for (const [piece, value] of values) {
    const text = piece.text;
    if (!text || value === text.textContent) continue;
    while (text.firstChild) text.removeChild(text.firstChild);
    text.appendChild(doc.createTextNode(value));
    text.setAttribute('xml:space', 'preserve');
  }
  return out;
}
