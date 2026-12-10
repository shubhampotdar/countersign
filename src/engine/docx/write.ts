/**
 * Writing documents: start from Main's .docx and rebuild the body from the
 * original paragraph XML of whichever side each paragraph came from, so
 * formatting, numbering and styles survive. Only paragraphs whose wording was
 * typed during conflict resolution get new runs (copying the first run's format).
 */
import type { Document, Element, Node } from '@xmldom/xmldom';
import { InvalidEditError } from '../common/errors';
import { limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { must } from '../common/must';
import { plural } from '../common/text';
import type { DocOrigin } from './merge';
import { bodyBlocks, loadDocx, type LoadedDocx } from './parse';
import { missingDeclarations, namespacesInScope, withBody, writeNode, XmlOut } from './xml-out';
import { childElements, firstRunProperties, rebuildChildren, serialize, textRun } from './word-xml';
import { oneAtATime } from '../common/one-at-a-time';

/*
 * Nothing here edits a body or a paragraph child by child, which costs the
 * square of its children (see `rebuildChildren`): each new element is built by
 * appending.
 */

const ELEMENT_NODE = 1;

/**
 * A copy of a paragraph holding one run of `text`, formatted like its first
 * run. Its paragraph properties, and any node that is not an element, stay as
 * they were; every other element (runs, fields, bookmarks) is dropped.
 */
function withText(doc: Document, paragraph: Element, text: string): Element {
  const runProperties = firstRunProperties(paragraph);
  const out = paragraph.cloneNode(false) as Element;
  for (let child = paragraph.firstChild; child; child = child.nextSibling)
    if (child.nodeType !== ELEMENT_NODE || child.nodeName === 'w:pPr')
      out.appendChild(child.cloneNode(true));
  out.appendChild(textRun(doc, text, runProperties, false));
  return out;
}

async function save({ zip, verified, doc }: LoadedDocx): Promise<Buffer> {
  zip.file('word/document.xml', serialize(doc));
  return verified.write(zip);
}

export async function writeMergedDocx(
  origins: DocOrigin[],
  sources: { main: Buffer; branch: Buffer; base: Buffer },
  limits: Limits,
): Promise<Buffer> {
  // The blocks taken from the draft and the starting point, as XML bytes, and
  // then Main: each version is read only when a merged block comes from it, and
  // its tree let go before the next is read, so one is held at a time.
  const taken = new Map<number, TakenBlock>();
  const scopes = new Map<OtherSide, Map<string, string>>();
  for (const side of ['branch', 'base'] as const) {
    if (!origins.some((origin) => origin.side === side)) continue;
    const version = await loadDocx(sources[side], limits);
    const elements = bodyBlocks(version.body);
    scopes.set(side, namespacesInScope(version.body));
    for (const [i, origin] of origins.entries()) {
      if (origin.side !== side) continue;
      const element = placed(version.doc, origin, elements);
      const xml = new XmlOut();
      writeNode(element, xml);
      const bytes = Buffer.concat(xml.take());
      // after "<" and the element's name, where the namespaces Main lacks are declared
      const name = 1 + Buffer.byteLength(element.nodeName);
      taken.set(i, { side, head: bytes.subarray(0, name), rest: bytes.subarray(name) });
    }
  }
  const out = await loadDocx(sources.main, limits);
  const mainScope = namespacesInScope(out.body);
  const declarations = new Map(
    [...scopes].map(([side, scope]) => [side, Buffer.from(missingDeclarations(scope, mainScope))]),
  );
  const mainElements = bodyBlocks(out.body);
  const content = new XmlOut();
  const writeBlocks = (): void => {
    for (const [i, origin] of origins.entries()) {
      const block = taken.get(i);
      if (block)
        content.pushBytes([
          block.head,
          must(declarations.get(block.side), 'its scope'),
          block.rest,
        ]);
      else writeNode(placed(out.doc, origin, mainElements), content);
    }
  };
  // Main's blocks give way to the merged ones, which go before the section properties
  const sectionProperties = childElements(out.body).find((child) => child.nodeName === 'w:sectPr');
  const replaced = new Set<Node>(mainElements);
  for (let child: Node | null = out.body.firstChild; child; child = child.nextSibling) {
    if (replaced.has(child)) continue;
    if (child === sectionProperties) writeBlocks();
    writeNode(child, content);
  }
  if (!sectionProperties) writeBlocks();
  out.zip.file('word/document.xml', withBody(out.doc, out.body, content.take()));
  return out.verified.write(out.zip);
}

type OtherSide = 'branch' | 'base';

/** A block of the draft or the starting point written as XML, split after its element's name. */
interface TakenBlock {
  side: OtherSide;
  head: Buffer;
  rest: Buffer;
}

/** The element a merged block is written from: its version's own, or a paragraph with the wording typed for it. */
function placed(doc: Document, origin: DocOrigin, elements: Element[]): Element {
  const element = must(elements[origin.index], 'a merged block is in its version');
  return origin.customText !== undefined && element.nodeName === 'w:p'
    ? withText(doc, element, origin.customText)
    : element;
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
  return oneAtATime(async () => {
    const docx = await loadDocx(buf, limitsOf(options));
    const elements = bodyBlocks(docx.body);
    for (const edit of edits) checkParagraphEdit(edit, elements);
    // each paragraph's state after its edits, in the order given, and what goes after it
    const blocks = new Map<Node, number>(elements.map((element, index) => [element, index]));
    const current = new Map<number, Element>();
    const deleted = new Set<number>();
    const after = new Map<number, Element[]>();
    for (const edit of edits) {
      const element = current.get(edit.index) ?? elements[edit.index];
      if (edit.op === 'delete') deleted.add(edit.index);
      else if (edit.op === 'insertAfter') {
        // a later paragraph inserted after the same one goes nearer to it
        const list = after.get(edit.index) ?? [];
        list.push(withText(docx.doc, element, edit.text));
        after.set(edit.index, list);
      } else current.set(edit.index, withText(docx.doc, element, edit.text));
    }
    rebuildChildren(docx.body, (child) => {
      const index = blocks.get(child);
      if (index === undefined) return undefined;
      const own = deleted.has(index) ? [] : [current.get(index) ?? child.cloneNode(true)];
      return [...own, ...(after.get(index) ?? []).toReversed()];
    });
    return save(docx);
  });
}
