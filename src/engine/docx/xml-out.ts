/**
 * A document's body written as XML text straight from parsed trees, never
 * built as new elements: the XML library holds each element in about half a
 * kilobyte, so a body of 100,000 paragraphs built as elements takes
 * gigabytes, and editing an element child by child takes minutes (the library
 * reindexes a parent's children on each insertion or removal). Used by the
 * redline (redline.ts) and the merge writer (write.ts).
 */
import { XMLSerializer, type Document, type Element, type Node } from '@xmldom/xmldom';
import { must } from '../common/must';
import { serialize } from './word-xml';

/** The XML node types written here; others are written by the XML library. */
const ELEMENT_NODE = 1;
const TEXT_NODE = 3;

export function isElement(node: Node): node is Element {
  return node.nodeType === ELEMENT_NODE;
}

/** Text as the XML library writes it in an element. */
export function escapeText(text: string): string {
  return text.replace(/[<&>]/g, (c) => (c === '<' ? '&lt;' : c === '>' ? '&gt;' : '&amp;'));
}

/** An attribute value as the XML library writes it. */
export function escapeAttribute(value: string): string {
  return value.replace(/[<>&"\t\n\r]/g, (c) => {
    if (c === '<') return '&lt;';
    if (c === '>') return '&gt;';
    if (c === '&') return '&amp;';
    if (c === '"') return '&quot;';
    return `&#${c.charCodeAt(0)};`;
  });
}

/** An element's start tag without its closing bracket: its name and attributes. */
export function startTag(element: Element): string {
  let tag = `<${element.nodeName}`;
  const { attributes } = element;
  for (let k = 0; k < attributes.length; k++) {
    const attribute = attributes.item(k);
    if (attribute) tag += ` ${attribute.name}="${escapeAttribute(attribute.value)}"`;
  }
  return tag;
}

/** Where XML text is written, a piece at a time. */
export interface Sink {
  push(...pieces: string[]): unknown;
}

/** Pieces gathered before they are joined and turned into bytes. */
const BATCH = 8192;

/**
 * XML text turned into UTF-8 bytes a batch of pieces at a time. A redline of
 * a large document is millions of short pieces: held until the end, they
 * and the strings joined from them take several times the size of the XML,
 * where a batch is let go while the runtime still collects it cheaply.
 */
export class XmlOut implements Sink {
  private pending: string[] = [];
  private chunks: Buffer[] = [];

  push(...pieces: string[]): void {
    for (const piece of pieces) this.pending.push(piece);
    if (this.pending.length >= BATCH) this.flush();
  }

  /** Bytes written by another `XmlOut`, added as they are. */
  pushBytes(chunks: Buffer[]): void {
    this.flush();
    for (const chunk of chunks) this.chunks.push(chunk);
  }

  /** What was written, as bytes; the writer is empty afterwards. */
  take(): Buffer[] {
    this.flush();
    const { chunks } = this;
    this.chunks = [];
    return chunks;
  }

  private flush(): void {
    if (!this.pending.length) return;
    this.chunks.push(Buffer.from(this.pending.join(''), 'utf8'));
    this.pending = [];
  }
}

/**
 * `node` as XML text, as the XML library writes it inside its own document:
 * a parsed document declares its namespaces where they are used, so none
 * need adding. Written into another document, an element needs the
 * declarations it lacks there (`missingDeclarations`) added to its start tag.
 */
export function writeNode(node: Node, out: Sink): void {
  if (node.nodeType === TEXT_NODE) {
    out.push(escapeText(node.nodeValue ?? ''));
    return;
  }
  if (!isElement(node)) {
    // comments, processing instructions, character data: no namespaces in them
    out.push(new XMLSerializer().serializeToString(node));
    return;
  }
  out.push(startTag(node));
  if (!node.firstChild) {
    out.push('/>');
    return;
  }
  out.push('>');
  for (let child: Node | null = node.firstChild; child; child = child.nextSibling)
    writeNode(child, out);
  out.push(`</${node.nodeName}>`);
}

/**
 * `doc` as XML bytes with the content of `body` replaced by `content`: the
 * document around the body is written by the XML library, the body by the
 * caller. `body` is taken out of `doc`.
 */
export function withBody(doc: Document, body: Element, content: Buffer[]): Buffer {
  const marker = `body-${Math.random().toString(36).slice(2, 12)}`;
  const shell = body.cloneNode(false) as Element;
  shell.appendChild(doc.createProcessingInstruction(marker, 'body'));
  must(body.parentNode, 'a body is in its document').replaceChild(shell, body);
  const [before, after] = serialize(doc).split(`<?${marker} body?>`);
  return Buffer.concat([
    Buffer.from(before),
    ...content,
    Buffer.from(must(after, 'the body is written')),
  ]);
}

/** The namespaces declared on `element` and its ancestors, by attribute name (`xmlns:w`), the nearest declaration winning. */
export function namespacesInScope(element: Element): Map<string, string> {
  const chain: Element[] = [];
  for (let node: Node | null = element; node && isElement(node); node = node.parentNode)
    chain.push(node);
  const scope = new Map<string, string>();
  for (const ancestor of chain.toReversed()) {
    const { attributes } = ancestor;
    for (let k = 0; k < attributes.length; k++) {
      const attribute = attributes.item(k);
      if (attribute && (attribute.name === 'xmlns' || attribute.name.startsWith('xmlns:')))
        scope.set(attribute.name, attribute.value);
    }
  }
  return scope;
}

/**
 * The declarations an element in scope `from` needs to mean the same in
 * scope `into`, as attribute text to add to its start tag: each namespace
 * `from` binds that `into` does not bind the same way.
 */
export function missingDeclarations(from: Map<string, string>, into: Map<string, string>): string {
  let text = '';
  for (const [name, value] of from)
    if (into.get(name) !== value) text += ` ${name}="${escapeAttribute(value)}"`;
  return text;
}
