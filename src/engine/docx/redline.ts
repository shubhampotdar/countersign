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
 *
 * The redlined body is written as XML text straight from the two versions'
 * trees (`Writer`), never built as new elements: the XML library holds each
 * element in about half a kilobyte, so marking up a body of 100,000
 * paragraphs, or a paragraph of 200,000 runs, as elements takes gigabytes
 * (and editing an element child by child takes minutes, as the library
 * reindexes a parent's children on each insertion or removal). The
 * starting point's tree is let go as soon as what the redline takes from it
 * is written. The text is turned into bytes a batch of pieces at a time
 * (`XmlOut`), so the pieces die young and the body is held once, as bytes,
 * not as pieces, joined strings and bytes. (Reading the draft twice instead, so the two trees are never
 * held at once, halves what is live but not what the process grows to: the
 * runtime lets garbage reach about the size of the live trees before it
 * collects.) Aligning paragraphs and diffing their words draw on one work
 * budget (docx/diff.ts DocWork); past it a paragraph is shown as one replaced
 * passage, which Word accepts or rejects all the same.
 */
import type { Element, Node } from '@xmldom/xmldom';
import type { AlignPair } from '../common/align';
import { EngineLimitError, limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { alignBlocks, DocWork, wordSegments } from './diff';
import {
  bodyGroups,
  type DocModel,
  loadDocx,
  modelFromBody,
  readDocument,
  visibleText,
} from './parse';
import {
  childElements,
  childNamed,
  contentBeyondText,
  firstRunProperties,
  tablePartsNamed,
} from './word-xml';
import {
  escapeAttribute,
  escapeText,
  isElement,
  type Sink,
  startTag,
  withBody,
  writeNode,
  XmlOut,
} from './xml-out';
import { oneAtATime } from '../common/one-at-a-time';
import { refuseNewFaults } from '../common/written-faults';

/** A run, or a hyperlink holding runs: what a revision wraps in a paragraph. */
function isRunLike(node: Node): boolean {
  return node.nodeName === 'w:r' || node.nodeName === 'w:hyperlink';
}

/**
 * A run (<w:r>) holding `text` as XML text, with tabs and line breaks as Word
 * stores them, and `runProperties` (already written) first; `deleted` writes
 * the text as <w:delText> for use inside a tracked deletion. The same XML as
 * word-xml.ts `textRun` serializes to.
 */
function runXml(text: string, runProperties: string, deleted: boolean): string {
  const name = deleted ? 'w:delText' : 'w:t';
  let out = `<w:r>${runProperties}`;
  for (const part of text.split(/(\t|\n)/)) {
    if (part === '\t') out += '<w:tab/>';
    else if (part === '\n') out += '<w:br/>';
    else if (part) out += `<${name} xml:space="preserve">${escapeText(part)}</${name}>`;
  }
  return `${out}</w:r>`;
}

/** Revision ids start here, clear of ids the document may already use for its own revisions. */
const FIRST_REVISION_ID = 1000;

type Revision = 'ins' | 'del';

/** Writes redlined blocks as XML text, with revisions of one author and one date and unique ids. */
class Writer {
  private nextId = FIRST_REVISION_ID;
  private readonly when: string;
  private readonly author: string;

  constructor(
    author: string,
    date: Date,
    private readonly work: DocWork,
  ) {
    // Word writes revision dates without milliseconds
    this.when = date.toISOString().replace(/\.\d+Z$/, 'Z');
    this.author = escapeAttribute(author);
  }

  /** The start tag of a revision element, without its closing bracket. */
  private revision(kind: Revision): string {
    return `<w:${kind} w:id="${this.nextId++}" w:author="${this.author}" w:date="${this.when}"`;
  }

  /** An element as it is. */
  plain(element: Element, out: Sink): void {
    writeNode(element, out);
  }

  /**
   * A block (of either version) with everything in it marked as inserted or
   * deleted: a paragraph's runs and its paragraph mark; in a table, every
   * paragraph, those in text boxes too, and every row.
   */
  marked(element: Element, kind: Revision, out: Sink): void {
    if (element.nodeName === 'w:p') this.markedParagraph(element, kind, false, false, out);
    else this.copy(element, kind, true, false, out);
  }

  /**
   * `node` written with, when `nested`, the paragraphs in it marked; with
   * `deletedText`, its text as <w:delText>, as inside a deletion; table rows
   * marked either way.
   */
  private copy(node: Node, kind: Revision, nested: boolean, deletedText: boolean, out: Sink): void {
    if (!isElement(node)) {
      writeNode(node, out);
      return;
    }
    if (deletedText && node.nodeName === 'w:t') {
      out.push(`<w:delText xml:space="preserve">${escapeText(node.textContent ?? '')}</w:delText>`);
      return;
    }
    if (nested && node.nodeName === 'w:p') {
      this.markedParagraph(node, kind, nested, deletedText, out);
      return;
    }
    if (node.nodeName === 'w:tr') {
      this.markedRow(node, kind, nested, deletedText, out);
      return;
    }
    out.push(startTag(node));
    if (!node.firstChild) {
      out.push('/>');
      return;
    }
    out.push('>');
    for (let child: Node | null = node.firstChild; child; child = child.nextSibling)
      this.copy(child, kind, nested, deletedText, out);
    out.push(`</${node.nodeName}>`);
  }

  /** A table row with its own revision in its properties (<w:trPr>, made when missing, after any <w:tblPrEx>). */
  private markedRow(
    row: Element,
    kind: Revision,
    nested: boolean,
    deletedText: boolean,
    out: Sink,
  ): void {
    const properties = childNamed(row, 'w:trPr');
    const exceptions = properties ? undefined : childNamed(row, 'w:tblPrEx');
    const mark = `${this.revision(kind)}/>`;
    out.push(startTag(row), '>');
    if (!properties && !exceptions) out.push(`<w:trPr>${mark}</w:trPr>`);
    for (let child: Node | null = row.firstChild; child; child = child.nextSibling) {
      if (child === properties) {
        out.push(startTag(properties), '>');
        for (let inner: Node | null = properties.firstChild; inner; inner = inner.nextSibling)
          this.copy(inner, kind, nested, deletedText, out);
        out.push(mark, '</w:trPr>');
        continue;
      }
      this.copy(child, kind, nested, deletedText, out);
      if (child === exceptions) out.push(`<w:trPr>${mark}</w:trPr>`);
    }
    out.push(`</${row.nodeName}>`);
  }

  /**
   * A paragraph with every run wrapped in a revision and its paragraph mark
   * recorded in its properties (<w:pPr><w:rPr>, made when missing).
   */
  private markedParagraph(
    paragraph: Element,
    kind: Revision,
    nested: boolean,
    deletedText: boolean,
    out: Sink,
  ): void {
    const properties = childNamed(paragraph, 'w:pPr');
    const mark = `${this.revision(kind)}/>`;
    out.push(startTag(paragraph), '>');
    if (!properties) out.push(`<w:pPr><w:rPr>${mark}</w:rPr></w:pPr>`);
    for (let child: Node | null = paragraph.firstChild; child; child = child.nextSibling) {
      if (child === properties) {
        this.markedProperties(properties, mark, kind, nested, deletedText, out);
      } else if (isRunLike(child)) {
        out.push(`${this.revision(kind)}>`);
        this.copy(child, kind, nested, deletedText || kind === 'del', out);
        out.push(`</w:${kind}>`);
      } else this.copy(child, kind, nested, deletedText, out);
    }
    out.push(`</${paragraph.nodeName}>`);
  }

  /** Paragraph properties with `mark` last in the paragraph mark's run properties (<w:rPr>, made when missing). */
  private markedProperties(
    properties: Element,
    mark: string,
    kind: Revision,
    nested: boolean,
    deletedText: boolean,
    out: Sink,
  ): void {
    const markProperties = childNamed(properties, 'w:rPr');
    out.push(startTag(properties), '>');
    for (let child: Node | null = properties.firstChild; child; child = child.nextSibling) {
      if (child !== markProperties) {
        this.copy(child, kind, nested, deletedText, out);
        continue;
      }
      out.push(startTag(markProperties), '>');
      for (let inner: Node | null = markProperties.firstChild; inner; inner = inner.nextSibling)
        this.copy(inner, kind, nested, deletedText, out);
      out.push(mark, '</w:rPr>');
    }
    if (!markProperties) out.push(`<w:rPr>${mark}</w:rPr>`);
    out.push(`</${properties.nodeName}>`);
  }

  /**
   * The paragraph rewritten as word-level revisions from `before` to `after`:
   * its properties (and any text between elements) stay, and its runs are
   * replaced by runs of the changed words, with its first run's properties.
   * What the paragraph (of the later version) holds besides text, its note and
   * comment references, pictures, bookmarks and comment ranges, stays where it
   * is in its words (word-xml.ts contentBeyondText).
   */
  reworded(paragraph: Element, before: string, after: string, out: Sink): void {
    const inner: string[] = [];
    for (let child: Node | null = paragraph.firstChild; child; child = child.nextSibling)
      if (!isElement(child) || child.nodeName === 'w:pPr') writeNode(child, inner);
    const runPropertiesElement = firstRunProperties(paragraph);
    const written: string[] = [];
    if (runPropertiesElement) writeNode(runPropertiesElement, written);
    const runProperties = written.join('');
    const { kept } = contentBeyondText(paragraph);
    let next = 0;
    /** The kept elements that stand at or before `at` in the later text. */
    const keptUpTo = (at: number): void => {
      for (; next < kept.length && kept[next].at <= at; next++)
        writeNode(kept[next].element, inner);
    };
    const words = (text: string, op: 'eq' | Revision): void => {
      if (!text) return;
      const run = runXml(text, runProperties, op === 'del');
      if (op === 'eq') inner.push(run);
      else inner.push(`${this.revision(op)}>`, run, `</w:${op}>`);
    };
    let at = 0;
    for (const segment of wordSegments(before, after, this.work)) {
      if (segment.op === 'del') {
        keptUpTo(at);
        words(segment.text, 'del');
        continue;
      }
      // the segment's words, cut where a kept element stands among them
      let from = 0;
      while (next < kept.length && kept[next].at < at + segment.text.length) {
        const cut = Math.max(from, kept[next].at - at);
        words(segment.text.slice(from, cut), segment.op);
        from = cut;
        keptUpTo(at + cut);
      }
      words(segment.text.slice(from), segment.op);
      at += segment.text.length;
    }
    keptUpTo(Number.POSITIVE_INFINITY);
    out.push(startTag(paragraph));
    if (!inner.length) out.push('/>');
    else out.push('>', inner.join(''), `</${paragraph.nodeName}>`);
  }

  /** `node` written with the elements in `replaced` written as their entry says. */
  replacing(node: Node, replaced: Map<Node, (out: Sink) => void>, out: Sink): void {
    const write = replaced.get(node);
    if (write) {
      write(out);
      return;
    }
    if (!isElement(node) || !node.firstChild) {
      writeNode(node, out);
      return;
    }
    out.push(startTag(node), '>');
    for (let child: Node | null = node.firstChild; child; child = child.nextSibling)
      this.replacing(child, replaced, out);
    out.push(`</${node.nodeName}>`);
  }
}

/** What a table cell holds that a reader sees: its paragraphs, nested tables and content controls. */
function cellContent(cell: Element): Element[] {
  return childElements(cell).filter((child) => /^w:(p|tbl|sdt)$/.test(child.nodeName));
}

/**
 * What of a table of the starting point its redline against the draft's
 * needs: per row, per cell, each piece of content's element name and text.
 */
type TableShape = Array<Array<Array<{ name: string; text: string }>>>;

function tableShape(table: Element): TableShape {
  return tablePartsNamed(table, 'w:tr').map((row) =>
    tablePartsNamed(row, 'w:tc').map((cell) =>
      cellContent(cell).map((element) => ({ name: element.nodeName, text: visibleText(element) })),
    ),
  );
}

/**
 * The paragraphs of the draft's table paired with the old texts of the
 * starting point's, cell by cell, when both have the same rows, the same
 * cells in each row and the same content in each cell, apart from the
 * wording of paragraphs; null when the shape changed.
 */
function pairedParagraphs(before: TableShape, after: Element): Array<[string, Element]> | null {
  const afterRows = tablePartsNamed(after, 'w:tr');
  if (before.length !== afterRows.length) return null;
  const pairs: Array<[string, Element]> = [];
  for (const [r, beforeCells] of before.entries()) {
    const afterCells = tablePartsNamed(afterRows[r], 'w:tc');
    if (beforeCells.length !== afterCells.length) return null;
    for (const [c, beforeContent] of beforeCells.entries()) {
      const afterContent = cellContent(afterCells[c]);
      if (beforeContent.length !== afterContent.length) return null;
      for (const [i, { name, text }] of beforeContent.entries()) {
        const counterpart = afterContent[i];
        if (name !== counterpart.nodeName) return null;
        if (name === 'w:p') pairs.push([text, counterpart]);
        else if (text !== visibleText(counterpart)) return null;
      }
    }
  }
  return pairs;
}

/** The draft's text, and the element name of each of its blocks. */
interface DraftText {
  model: DocModel;
  names: string[];
}

/**
 * What the redline takes from the starting point, for each aligned pair:
 * the old block marked as deleted, when it may be shown so (a deleted
 * block, a changed block other than a paragraph); a changed table's shape.
 */
interface OldSide {
  pairs: AlignPair[];
  texts: string[];
  deleted: Array<Buffer[] | undefined>;
  tables: Map<number, TableShape>;
}

/**
 * Align the starting point with the draft and take from the starting point
 * what the redline needs of it, as text and data: its tree is let go when
 * this returns.
 */
async function oldSide(
  base: Buffer,
  limits: Limits,
  draft: DraftText,
  writer: Writer,
  work: DocWork,
): Promise<OldSide> {
  const old = await loadDocx(base, limits);
  const model = modelFromBody(old.body, limits);
  const groups = bodyGroups(old.body);
  const pairs = alignBlocks(model, draft.model, work);
  const deleted: Array<Buffer[] | undefined> = [];
  const tables = new Map<number, TableShape>();
  pairs.forEach((pair, k) => {
    if (pair.a === null) return;
    const group = groups[pair.a];
    const element = group[group.length - 1];
    if (pair.b !== null) {
      if (model.blocks[pair.a].text === draft.model.blocks[pair.b].text) return;
      // a paragraph joined from several is redlined whole: deleted, and the draft's inserted
      const name = group.length > 1 ? 'joined' : draft.names[pair.b];
      if (name === element.nodeName && name === 'w:p') return;
      if (name === element.nodeName && name === 'w:tbl') tables.set(k, tableShape(element));
    }
    const out = new XmlOut();
    for (const part of group) writer.marked(part, 'del', out);
    deleted[k] = out.take();
  });
  return { pairs, texts: model.blocks.map((block) => block.text), deleted, tables };
}

/** The redline of one aligned pair, from the draft's element and what was taken from the starting point. */
function redlinePair(
  writer: Writer,
  old: OldSide,
  k: number,
  group: Element[] | undefined,
  afterText: string,
  out: XmlOut,
): void {
  const pair = old.pairs[k];
  const deleted = old.deleted[k];
  if (!group) {
    if (deleted !== undefined) out.pushBytes(deleted);
    return;
  }
  if (pair.a === null) {
    for (const part of group) writer.marked(part, 'ins', out);
    return;
  }
  const beforeText = old.texts[pair.a];
  if (beforeText === afterText) {
    for (const part of group) writer.plain(part, out);
    return;
  }
  const after = group[group.length - 1];
  const shape = old.tables.get(k);
  const paired = shape ? pairedParagraphs(shape, after) : null;
  if (paired) {
    const reworded = new Map<Node, (into: Sink) => void>();
    for (const [oldText, current] of paired) {
      const newText = visibleText(current);
      if (oldText !== newText)
        reworded.set(current, (into) => writer.reworded(current, oldText, newText, into));
    }
    writer.replacing(after, reworded, out);
    return;
  }
  if (deleted === undefined) {
    writer.reworded(after, beforeText, afterText, out);
    return;
  }
  out.pushBytes(deleted);
  for (const part of group) writer.marked(part, 'ins', out);
}

export async function redlineDocx(
  base: Buffer,
  head: Buffer,
  author: string,
  date: Date,
  options?: ReadOptions,
): Promise<Buffer> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const work = new DocWork();
    const writer = new Writer(author, date, work);
    const out = await loadDocx(head, limits);
    const { doc, body } = out;
    const headGroups = bodyGroups(body);
    const draft: DraftText = {
      model: modelFromBody(body, limits),
      names: headGroups.map((group) => (group.length > 1 ? 'joined' : group[0].nodeName)),
    };
    const old = await oldSide(base, limits, draft, writer, work);

    const content = new XmlOut();
    const writeBlocks = (): void =>
      old.pairs.forEach((pair, k) => {
        const after = pair.b === null ? undefined : headGroups[pair.b];
        const afterText = pair.b === null ? '' : draft.model.blocks[pair.b].text;
        redlinePair(writer, old, k, after, afterText, content);
      });
    // the redlined blocks take the place of the draft's, before the section properties
    const sectionProperties = childElements(body).find((child) => child.nodeName === 'w:sectPr');
    const replaced = new Set<Node>(headGroups.flat());
    for (let child: Node | null = body.firstChild; child; child = child.nextSibling) {
      if (replaced.has(child)) continue;
      if (child === sectionProperties) writeBlocks();
      writeNode(child, content);
    }
    if (!sectionProperties) writeBlocks();
    const xml = withBody(doc, body, content.take());
    out.zip.file('word/document.xml', xml);
    const written = await out.verified.write(out.zip);
    // the redline holds both versions and the marks between them: one past what the reader
    // takes is not read back (as a workbook write past the limits is not, xlsx/write.ts)
    try {
      refuseNewFaults([base, head], written, (bytes) => readDocument(bytes, limits), 'The redline');
    } catch (error) {
      if (!(error instanceof EngineLimitError)) throw error;
    }
    return written;
  });
}
