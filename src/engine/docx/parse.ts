/**
 * .docx -> flat list of blocks (paragraphs and tables) with plain text, the
 * paragraph style and simple run formatting. We never diff XML or runs (Word
 * re-splits runs on every save); we diff the visible text.
 */
import { bookmarkNames } from './bookmarks';
import { createHash } from 'node:crypto';
import type JSZip from 'jszip';
import { noteReadFrom } from '../common/written-faults';
import { DOMParser, type Document, type Element } from '@xmldom/xmldom';
import { Package, readPackage } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { DEFAULT_LIMITS, limitsOf, type Limits, type ReadOptions } from '../common/limits';
import { mainPartOf, ROOT_RELATIONSHIPS } from '../common/main-part';
import { TextCount } from '../common/text-count';
import { DOCUMENT_PART, documentSizeCheck } from './size-check';
import { docResidueOf, type DocResidue } from './residue';
import { attachResidue } from '../xlsx/residue';
import { childElements, childNamed, childrenNamed, tablePartsNamed } from './word-xml';
import { oneAtATime } from '../common/one-at-a-time';
import { plural } from '../common/text';
import type { TrackedChanges } from '../items';
import { readDocItems, type DocNoteItem, type DocPartItem } from './items';

export interface DocRun {
  text: string;
  b?: boolean;
  i?: boolean;
  u?: boolean;
}

export interface DocBlock {
  index: number;
  kind: 'p' | 'table';
  text: string;
  style?: string;
  /** 0 = title, 1..6 = heading level */
  level?: number;
  numbered?: boolean;
  align?: string;
  runs?: DocRun[];
  rows?: string[][];
  /**
   * the block's formatting: a hash of its XML with the text left out (and
   * the revision ids Word writes on every save), so a paragraph reformatted
   * and not reworded is a change (merge.ts)
   */
  shape?: string;
  /**
   * how the block looks to a reader: its formatting as a hash like `shape`,
   * read with tracked changes accepted and without bookmarks, comment ranges
   * or the cuts between runs of one format (`lookOf`); what the comparison
   * calls reformatted (diff.ts), where the merge keeps to `shape`
   */
  look?: string;
  /** the text of the text boxes a paragraph holds, which `text` leaves out; absent when none */
  boxText?: string;
  /** the names of the bookmarks the block holds, as written; absent when none (bookmarks.ts) */
  bookmarks?: string[];
  /**
   * A table's merged cells, in the shape of `rows`: for each visible cell, the
   * grid columns it covers (`col`, w:gridSpan, 1 by default) and the rows it
   * covers from a vertical merge's first cell (`row`, w:vMerge, 1 by default).
   * A cell continuing a vertical merge stays in `rows` (its text empty) and
   * has `row: 0`. Absent when no cell is merged.
   */
  spans?: Array<Array<{ col: number; row: number }>>;
}

export interface DocModel {
  blocks: DocBlock[];
  /** tracked changes the document arrived with, which the model holds as if accepted; absent when none */
  tracked?: TrackedChanges;
  /** headers and footers, by section; absent when there are none */
  headersFooters?: DocPartItem[];
  /** footnotes and endnotes, in the order of their references; absent when there are none */
  notes?: DocNoteItem[];
  /** what the reader could not represent, for every diff and merge of the document to show */
  notices?: string[];
  /** what the package holds beyond the model, for the diff to compare after it (residue.ts); set when read from a file */
  residue?: DocResidue;
  /** a document the engine wrote: faults Word would repair in it, which none it was written from had (common/written-faults.ts) */
  faults?: string[];
}

/** Characters of <w:t> text the reader put into the model, to hold against what the body has. */
interface Tally {
  chars: number;
}

export interface LoadedDocx {
  zip: JSZip;
  /** the verified package `zip` was made from, which writes it back (`Package.write`) */
  verified: Package;
  doc: Document;
  body: Element;
}

/** Elements whose content is not visible text: properties and field codes. */
const HIDDEN_ELEMENTS = new Set(['w:pPr', 'w:rPr', 'w:instrText', 'w:fldChar']);

/** Tracked deletions: read as if accepted, so their text is gone. */
const DELETED_ELEMENTS = new Set(['w:del', 'w:moveFrom']);

/** An attribute by its prefixed name, or by its local name as some writers omit the prefix. */
function attr(element: Element | undefined, name: string): string | undefined {
  if (!element) return undefined;
  return element.getAttribute(name) ?? element.getAttribute(name.replace(/^w:/, '')) ?? undefined;
}

/** Whether a toggle property such as <w:b/> or <w:b w:val="1"/> is on. */
function isOn(element: Element | undefined): boolean {
  if (!element) return false;
  const value = attr(element, 'w:val');
  return value === undefined || value === '' || !/^(0|false|off|none)$/i.test(value);
}

function runFormat(run: Element): Omit<DocRun, 'text'> {
  const properties = childNamed(run, 'w:rPr');
  const underline = childNamed(properties, 'w:u');
  return {
    b: isOn(childNamed(properties, 'w:b')) || undefined,
    i: isOn(childNamed(properties, 'w:i')) || undefined,
    u: (underline && attr(underline, 'w:val') !== 'none') || undefined,
  };
}

function runText(run: Element, tally?: Tally): string {
  let text = '';
  for (const child of childElements(run)) {
    if (child.nodeName === 'w:t') {
      const t = child.textContent ?? '';
      text += t;
      if (tally) tally.chars += t.length;
    } else if (child.nodeName === 'w:tab') text += '\t';
    else if (child.nodeName === 'w:br' || child.nodeName === 'w:cr') text += '\n';
    else if (child.nodeName === 'w:noBreakHyphen') text += '-';
  }
  return text;
}

/** Push elements onto a stack so that the first of them is popped first. */
function pushLastFirst(stack: Element[], elements: Element[]): void {
  for (let i = elements.length - 1; i >= 0; i--) stack.push(elements[i]);
}

/**
 * Visible text of a paragraph-like element, collecting runs with formatting.
 * The walk keeps its own stack, so however deep the elements nest it cannot
 * overflow the call stack.
 */
function paragraphText(paragraph: Element, tally?: Tally): { text: string; runs: DocRun[] } {
  const runs: DocRun[] = [];
  // children still to visit, last first
  const pending: Element[] = [];
  pushLastFirst(pending, childElements(paragraph));
  for (let child = pending.pop(); child; child = pending.pop()) {
    const name = child.nodeName;
    if (DELETED_ELEMENTS.has(name) || HIDDEN_ELEMENTS.has(name)) continue;
    if (name !== 'w:r') {
      // hyperlinks, insertions, content controls: their runs are visible
      pushLastFirst(pending, childElements(child));
      continue;
    }
    const format = runFormat(child);
    const text = runText(child, tally);
    if (!text) continue;
    const previous = runs.at(-1);
    const sameFormat =
      previous && previous.b === format.b && previous.i === format.i && previous.u === format.u;
    if (previous && sameFormat) previous.text += text;
    else runs.push({ text, ...format });
  }
  return { text: runs.map((run) => run.text).join(''), runs };
}

/** The text a reader sees in an element (a paragraph, or anything holding paragraphs), changes accepted. */
export function visibleText(element: Element): string {
  return paragraphText(element).text;
}

/** Packages read with the document profile, the only ones the document reader parses. */
const documentPackages = new WeakSet<Package>();

/** Read a document's package once: every limit on what it declares is checked here. */
export function readDocument(buf: Uint8Array, limits: Limits): Package {
  const pkg = readPackage(buf, limits, documentSizeCheck(limits));
  // the document Word opens, which the root relationships name: refused unless it is the one read here
  const main = mainPartOf(pkg.text(ROOT_RELATIONSHIPS), limits.depth);
  if (main?.part !== DOCUMENT_PART || !pkg.has(DOCUMENT_PART))
    throw new InvalidFileError('wrong-kind', 'This file is not a Word document.');
  documentPackages.add(pkg);
  return pkg;
}

/** xmldom reports what it finds to this instead of the console; anything but a warning stops it. */
function stopSilently(level: 'warning' | 'error' | 'fatalError'): void {
  if (level !== 'warning') throw new Error('not well-formed');
}

/**
 * Open a document and parse its main part, from its verified package (or from
 * bytes, read here). The parser is given the text of the part the scan
 * checked, and its own messages, which can quote the file, are not passed on.
 */
export async function loadDocx(source: Uint8Array | Package, limits: Limits): Promise<LoadedDocx> {
  const pkg = source instanceof Package ? source : readDocument(source, limits);
  if (!documentPackages.has(pkg)) throw new Error('loadDocx needs a package read by readDocument');
  let doc: Document;
  try {
    doc = new DOMParser({ onError: stopSilently }).parseFromString(
      pkg.text(DOCUMENT_PART) ?? '',
      'text/xml',
    );
  } catch {
    throw new InvalidFileError(
      'damaged',
      'The document is damaged: its text is not well-formed XML.',
    );
  }
  const body = doc.getElementsByTagName('w:body')[0];
  if (!body) throw new InvalidFileError('damaged', 'The document is damaged: it has no body.');
  return { zip: pkg.jszip(), verified: pkg, doc, body };
}

/** Whether a properties element (<w:rPr>, <w:trPr>) records a tracked deletion of what it belongs to. */
function recordsDeletion(properties: Element | undefined): boolean {
  return !!properties && childElements(properties).some((k) => DELETED_ELEMENTS.has(k.nodeName));
}

/**
 * A paragraph whose paragraph mark is a tracked deletion (w:del, or w:moveFrom
 * when the text moved away). Accepted, the paragraph joins the next one. An
 * inserted mark (w:ins, w:moveTo) is a paragraph break that stays when
 * accepted, so a paragraph with one is read as it stands.
 */
function markDeleted(element: Element): boolean {
  return (
    element.nodeName === 'w:p' && recordsDeletion(childNamed(childNamed(element, 'w:pPr'), 'w:rPr'))
  );
}

/** A table row whose row mark is a tracked deletion. */
function rowDeleted(row: Element): boolean {
  return recordsDeletion(childNamed(row, 'w:trPr'));
}

/** A table a reader no longer sees once changes are accepted: its every row is a tracked deletion. */
function trackedAsDeleted(element: Element): boolean {
  if (element.nodeName !== 'w:tbl') return false;
  const rows = childrenNamed(element, 'w:tr');
  return rows.length > 0 && rows.every(rowDeleted);
}

/**
 * The body's blocks (paragraphs, tables, content controls), each as the
 * elements it is written from, in document order. Documents with tracked
 * changes are read as if every change were accepted: a paragraph whose mark
 * is deleted joins the paragraph after it, so the two are one block, and a
 * table whose rows are all deleted goes with the block after it, which shows
 * nothing of it. The last element of a block is the one a reader sees as it
 * (the paragraph whose mark survives). A paragraph cannot join a table, so
 * one with a deleted mark before a table, or at the end, stands alone.
 */
export function bodyGroups(body: Element): Element[][] {
  const groups: Element[][] = [];
  let lead: Element[] = [];
  // the paragraphs waiting in `lead` stand alone; deleted tables wait for what follows
  const standAlone = (): void => {
    let tables: Element[] = [];
    for (const element of lead)
      if (element.nodeName === 'w:p') {
        groups.push([...tables, element]);
        tables = [];
      } else tables.push(element);
    lead = tables;
  };
  for (const child of childElements(body)) {
    const name = child.nodeName;
    if (name === 'w:sectPr' || name === 'w:bookmarkStart' || name === 'w:bookmarkEnd') continue;
    if (markDeleted(child) || trackedAsDeleted(child)) {
      lead.push(child);
      continue;
    }
    if (name !== 'w:p') standAlone();
    groups.push([...lead, child]);
    lead = [];
  }
  standAlone();
  if (lead.length && groups.length) groups.at(-1)?.push(...lead);
  return groups;
}

/** The element a reader sees as each block: the last of its group. */
export function bodyBlocks(body: Element): Element[] {
  return bodyGroups(body).map((group) => group[group.length - 1]);
}

/** A table's visible rows, each a list of its cells' text. */
function tableRows(table: Element, tally: Tally | undefined, depth: number): string[][] {
  return tablePartsNamed(table, 'w:tr')
    .filter((row) => !rowDeleted(row))
    .map((row) =>
      tablePartsNamed(row, 'w:tc')
        .filter((cell) => !cellDeleted(cell))
        // a cell holds its text boxes' text, so a box edited goes with its cell (twelfth review, should 6)
        .map((cell) => withBoxes(cellText(cell, tally, depth), cell)),
    );
}

/** A table's visible cells by row, as the model's `rows` lists their text. */
export function visibleCells(table: Element): Element[][] {
  return tablePartsNamed(table, 'w:tr')
    .filter((row) => !rowDeleted(row))
    .map((row) => tablePartsNamed(row, 'w:tc').filter((cell) => !cellDeleted(cell)));
}

/**
 * A table's merged cells (`DocBlock.spans`), by the grid column each visible
 * cell starts at: a vertical merge's first cell covers itself and every
 * continuing cell below it in the same column. Undefined when none is merged.
 */
export function tableSpans(table: Element): Array<Array<{ col: number; row: number }>> | undefined {
  const rows = visibleCells(table);
  const read = rows.map((cells) => {
    let column = 0;
    return cells.map((cell) => {
      const span = Number(attr(childNamed(childNamed(cell, 'w:tcPr'), 'w:gridSpan'), 'w:val') ?? 1);
      const col = Number.isInteger(span) && span > 0 ? span : 1;
      const merge = childNamed(childNamed(cell, 'w:tcPr'), 'w:vMerge');
      const vMerge = merge
        ? attr(merge, 'w:val') === 'restart'
          ? 'restart'
          : 'continue'
        : undefined;
      const at = column;
      column += col;
      return { col, at, vMerge };
    });
  });
  if (!read.some((cells) => cells.some((cell) => cell.col > 1 || cell.vMerge))) return undefined;
  return read.map((cells, r) =>
    cells.map(({ col, at, vMerge }) => {
      if (vMerge === 'continue') return { col, row: 0 };
      if (vMerge !== 'restart') return { col, row: 1 };
      let row = 1;
      for (let below = r + 1; below < read.length; below++) {
        const next = read[below].find((cell) => cell.at === at);
        if (next?.vMerge !== 'continue') break;
        row++;
      }
      return { col, row };
    }),
  );
}

/** A table cell whose deletion is tracked (w:cellDel): accepted, it is gone. */
function cellDeleted(cell: Element): boolean {
  return !!childNamed(childNamed(cell, 'w:tcPr'), 'w:cellDel');
}

/**
 * A table cell's text, its content walked as the body's is: paragraphs, tables
 * nested in it (rows on lines, cells between bars), and the content of content
 * controls and custom XML around either, one line each.
 */
function cellText(cell: Element, tally: Tally | undefined, depth: number): string {
  const lines: string[] = [];
  // the text of paragraphs whose mark is deleted, joining the next paragraph in the cell
  let joining: string | null = null;
  // a paragraph cannot join a table: one waiting to join keeps its text
  const flush = (): void => {
    if (joining !== null) lines.push(joining);
    joining = null;
  };
  const walk = (parent: Element, level: number): void => {
    for (const child of childElements(parent)) {
      const name = child.nodeName;
      if (name === 'w:tcPr' || DELETED_ELEMENTS.has(name) || HIDDEN_ELEMENTS.has(name)) continue;
      if (name === 'w:p') {
        const text: string = (joining ?? '') + paragraphText(child, tally).text;
        joining = null;
        if (markDeleted(child)) joining = text;
        else lines.push(text);
        continue;
      }
      if (name === 'w:tbl') {
        if (level >= depth)
          throw new InvalidFileError(
            'damaged',
            'The document is damaged: its tables nest too deeply.',
          );
        if (trackedAsDeleted(child)) continue;
        flush();
        lines.push(
          tableRows(child, tally, depth - 1)
            .map((row) => row.join(' | '))
            .join('\n'),
        );
      } else if (name === 'w:sdt') {
        const content = childNamed(child, 'w:sdtContent');
        if (content) walk(content, level);
      } else if (
        name === 'w:customXml' ||
        name === 'w:smartTag' ||
        name === 'w:ins' ||
        name === 'w:moveTo'
      )
        walk(child, level);
      else {
        // anything else holding runs (bookmarks hold none)
        const text = paragraphText(child, tally).text;
        if (text) {
          flush();
          lines.push(text);
        }
      }
    }
  };
  walk(cell, 0);
  // a cell's last paragraph mark cannot be deleted: Word keeps the text
  flush();
  return lines.join('\n');
}

/** Attributes that say nothing about how a block looks: revision ids, namespaces. */
const SHAPE_NOISE = /^(xmlns(:.*)?|w:rsid\w*|w14:paraId|w14:textId)$/;

/** Marks the end of an element in the walk below. */
const END = {} as Element;

/**
 * The text of a text box, which the model does not read as text: it counts in
 * the shape of the block that holds it, so a side that changed it changed
 * that block for the merge (eleventh review, should 4). The comparison names
 * it through the residue (the text in text boxes in paragraph N), not as the
 * paragraph reformatted.
 */
const TEXT_BOX = 'w:txbxContent';

/**
 * The text of the text boxes in `elements`, each once: a box Word writes
 * twice, as a drawing and as its fallback (mc:Fallback) for older readers,
 * counts as the drawing.
 */
function textBoxText(elements: Element[]): string {
  const texts: string[] = [];
  const pending = elements.toReversed();
  for (let element = pending.pop(); element; element = pending.pop()) {
    if (element.nodeName === 'mc:Fallback') continue;
    if (element.nodeName === TEXT_BOX) {
      texts.push(element.textContent ?? '');
      continue;
    }
    const children = childElements(element);
    for (let i = children.length - 1; i >= 0; i--) pending.push(children[i]);
  }
  return texts.join('\n');
}

/**
 * A hash of the elements and attributes of `elements`, text left out but a
 * text box's; a table's leaves its boxes' text out too (`boxes` false), as its
 * cells hold it.
 */
function shapeOf(elements: Element[], boxes = true): string {
  const hash = createHash('sha256');
  const pending = elements.toReversed();
  for (let element = pending.pop(); element; element = pending.pop()) {
    if (element === END) {
      hash.update('>');
      continue;
    }
    hash.update(`<${element.nodeName}`);
    const attributes: string[] = [];
    for (let i = 0; i < element.attributes.length; i++) {
      const attribute = element.attributes[i];
      if (!SHAPE_NOISE.test(attribute.name))
        attributes.push(`${attribute.name}=${attribute.value}`);
    }
    hash.update(attributes.toSorted().join(' '));
    if (boxes && element.nodeName === TEXT_BOX) hash.update(`"${element.textContent ?? ''}"`);
    pending.push(END);
    const children = childElements(element);
    for (let i = children.length - 1; i >= 0; i--) pending.push(children[i]);
  }
  return hash.digest('base64');
}

/**
 * Attributes that say nothing about how a block looks to a reader: revision ids,
 * namespaces, spacing kept, and the numbers that tie it to the rest of the package
 * (relationship ids, note and comment ids), which a merge renumbers when it carries the block
 */
const LOOK_NOISE = /^(xmlns(:.*)?|w:rsid\w*|w14:paraId|w14:textId|xml:space|r:\w+|w:id)$/;

/**
 * What a reader no longer sees once tracked changes are accepted: deleted
 * content and the records of former formatting. Left out of a block's look,
 * as they are of its text.
 */
const LOOK_REJECTED = new Set([
  ...DELETED_ELEMENTS,
  'w:rPrChange',
  'w:pPrChange',
  'w:sectPrChange',
  'w:tblPrChange',
  'w:tblPrExChange',
  'w:trPrChange',
  'w:tcPrChange',
  'w:tblGridChange',
  'w:numberingChange',
  // markers of where a bookmark, a comment or a permission starts and ends: nothing a reader sees
  'w:bookmarkStart',
  'w:bookmarkEnd',
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:permStart',
  'w:permEnd',
  'w:moveFromRangeStart',
  'w:moveFromRangeEnd',
  'w:moveToRangeStart',
  'w:moveToRangeEnd',
  'w:customXmlInsRangeStart',
  'w:customXmlInsRangeEnd',
  'w:customXmlDelRangeStart',
  'w:customXmlDelRangeEnd',
]);
/** Wrappers whose content stays once changes are accepted, and the wrapper goes. */
const LOOK_UNWRAPPED = new Set(['w:ins', 'w:moveTo']);

/** The element as a token: its name and its attributes that matter, sorted. */
function lookToken(element: Element): string {
  const attributes: string[] = [];
  for (let i = 0; i < element.attributes.length; i++) {
    const attribute = element.attributes[i];
    if (!LOOK_NOISE.test(attribute.name)) attributes.push(`${attribute.name}=${attribute.value}`);
  }
  return `<${element.nodeName} ${attributes.toSorted().join(' ')}`;
}

/** The tokens of `element` and what it holds, as accepted, into `out`. */
function lookTokens(element: Element, out: string[]): void {
  if (LOOK_REJECTED.has(element.nodeName)) return;
  if (LOOK_UNWRAPPED.has(element.nodeName)) {
    for (const child of childElements(element)) lookTokens(child, out);
    return;
  }
  if (element.nodeName === 'w:r') {
    // a run is its format and its pieces: how the text is cut into runs is no difference
    const format: string[] = [];
    const properties = childNamed(element, 'w:rPr');
    if (properties) lookTokens(properties, format);
    const prefix = `r${format.join('')}|`;
    for (const child of childElements(element)) {
      if (child.nodeName === 'w:rPr') continue;
      const piece: string[] = [];
      lookTokens(child, piece);
      if (!piece.length) continue;
      const token = prefix + piece.join('');
      // text cut in two (w:t, w:t) is one text
      if (out.at(-1) !== token || child.nodeName !== 'w:t') out.push(token);
    }
    return;
  }
  out.push(lookToken(element));
  for (const child of childElements(element)) lookTokens(child, out);
  out.push('>');
}

/**
 * A hash of the elements and attributes of `elements`, text left out, as
 * read with tracked changes accepted and with the cuts between runs of one
 * format ignored.
 */
function lookOf(elements: Element[]): string {
  const tokens: string[] = [];
  for (const element of elements) lookTokens(element, tokens);
  return createHash('sha256').update(tokens.join('\n')).digest('base64');
}

function tableBlock(
  table: Element,
  index: number,
  text: TextCount,
  tally?: Tally,
  depth = MAX_TABLE_NESTING,
): DocBlock {
  const rows = tableRows(table, tally, depth);
  for (const row of rows) for (const cell of row) text.add(cell);
  const block: DocBlock = {
    index,
    kind: 'table',
    text: rows.map((row) => row.join(' | ')).join('\n'),
    rows,
    // its boxes' text is its cells' (`withBoxes`), not its shape
    shape: shapeOf([table], false),
    look: lookOf([table]),
  };
  const spans = tableSpans(table);
  if (spans) block.spans = spans;
  text.add(block.text);
  return block;
}

/** The runs of paragraphs read as one, joined where they meet in the same format. */
function joinedRuns(paragraphs: Element[], tally?: Tally): DocRun[] {
  const runs: DocRun[] = [];
  for (const paragraph of paragraphs)
    for (const run of paragraphText(paragraph, tally).runs) {
      const previous = runs.at(-1);
      if (previous && previous.b === run.b && previous.i === run.i && previous.u === run.u)
        previous.text += run.text;
      else runs.push({ ...run });
    }
  return runs;
}

/** A block from its group (`bodyGroups`): the paragraph whose mark survives gives its properties. */
function blockFromGroup(
  group: Element[],
  index: number,
  count: TextCount,
  tally?: Tally,
): DocBlock {
  const element = group[group.length - 1];
  if (element.nodeName === 'w:tbl') return tableBlock(element, index, count, tally);
  const properties = childNamed(element, 'w:pPr');
  const style = attr(childNamed(properties, 'w:pStyle'), 'w:val');
  const runs =
    group.length === 1
      ? paragraphText(element, tally).runs
      : joinedRuns(
          group.filter((part) => part.nodeName !== 'w:tbl'),
          tally,
        );
  const text = runs.map((run) => run.text).join('');
  // the text, and the same text again in its runs
  count.add(text);
  count.add(text);
  const block: DocBlock = {
    index,
    kind: 'p',
    text,
    runs,
    shape: shapeOf(group),
    look: lookOf(group),
  };
  const boxText = textBoxText(group);
  if (boxText) block.boxText = boxText;
  if (style) block.style = style;
  const heading = style ? /^heading\s?(\d)$/i.exec(style) : null;
  if (heading) block.level = parseInt(heading[1], 10);
  else if (style && /^title$/i.test(style)) block.level = 0;
  if (childNamed(properties, 'w:numPr')) block.numbered = true;
  const alignment = attr(childNamed(properties, 'w:jc'), 'w:val');
  if (alignment) block.align = alignment;
  return block;
}

/**
 * A header's, footer's or note's text, as a reader sees it: its paragraphs,
 * then its text boxes' text, as the body's blocks hold theirs (`boxText`).
 * Without the boxes a side that changed only a box in a header changed
 * nothing the merge saw, and the other side's header stood (twelfth review,
 * must 2).
 */
function itemText(element: Element): string {
  return withBoxes(cellText(element, undefined, MAX_TABLE_NESTING), element);
}

/** A text with the text of the boxes in `element` after it, on a line of its own. */
function withBoxes(text: string, element: Element): string {
  const boxes = textBoxText([element]);
  return boxes ? (text ? `${text}\n${boxes}` : boxes) : text;
}

/** The model of a loaded document's body; throws `EngineLimitError` once its text passes `limits.text`. */
export function modelFromBody(
  body: Element,
  limits: Limits = DEFAULT_LIMITS,
  pkg?: Package,
): DocModel {
  const text = new TextCount(limits);
  const tally: Tally = { chars: 0 };
  const groups = bodyGroups(body);
  const model: DocModel = {
    blocks: groups.map((group, i) => {
      const block = blockFromGroup(group, i, text, tally);
      const names = bookmarkNames(group);
      if (names.length) block.bookmarks = names;
      return block;
    }),
  };
  if (pkg) {
    const items = readDocItems(pkg, body, groups, limits, text, itemText);
    if (items.headersFooters.length) model.headersFooters = items.headersFooters;
    if (items.notes.length) model.notes = items.notes;
    attachResidue(model, docResidueOf(pkg, body, groups));
  }
  const tracked = trackedChanges(body);
  if (tracked) model.tracked = tracked;
  const notices = [
    ...unreadTextNotices(body, tally.chars),
    unknownContentNotice(body),
    trackedChangesNotice(model),
  ].filter((notice): notice is string => !!notice);
  if (notices.length) model.notices = notices;
  return model;
}

const INSERTIONS = ['w:ins', 'w:moveTo'];
const DELETIONS = ['w:del', 'w:moveFrom'];
const MAX_AUTHORS = 20;

/** The tracked insertions and deletions in a body, and who made them; undefined when there are none. */
export function trackedChanges(body: Element): TrackedChanges | undefined {
  let insertions = 0;
  let deletions = 0;
  const authors: string[] = [];
  // in document order, as a person meets them
  const pending: Element[] = [];
  pushLastFirst(pending, childElements(body));
  for (let element = pending.pop(); element; element = pending.pop()) {
    const name = element.nodeName;
    const inserted = INSERTIONS.includes(name);
    if (inserted || DELETIONS.includes(name)) {
      if (inserted) insertions++;
      else deletions++;
      const author = attr(element, 'w:author')?.trim();
      if (author && authors.length < MAX_AUTHORS && !authors.includes(author)) authors.push(author);
    }
    const children = childElements(element);
    for (let i = children.length - 1; i >= 0; i--) pending.push(children[i]);
  }
  return insertions || deletions ? { insertions, deletions, authors } : undefined;
}

/** One sentence on the tracked changes a document arrived with, or undefined when it has none. */
export function trackedChangesNotice(model: DocModel): string | undefined {
  const tracked = model.tracked;
  if (!tracked) return undefined;
  const counts = [
    tracked.insertions ? plural(tracked.insertions, 'insertion', 'insertions') : '',
    tracked.deletions ? plural(tracked.deletions, 'deletion', 'deletions') : '',
  ]
    .filter(Boolean)
    .join(' and ');
  const by = tracked.authors.length
    ? `, by ${tracked.authors.length > 3 ? `${tracked.authors.slice(0, 3).join(', ')} and others` : listOf(tracked.authors)}`
    : '';
  return `This document has tracked changes (${counts}${by}). They are compared and merged as if accepted; paragraphs written unchanged keep them as tracked changes.`;
}

/** "A", "A and B", "A, B and C" */
function listOf(items: string[]): string {
  return items.length < 2 ? items.join('') : `${items.slice(0, -1).join(', ')} and ${items.at(-1)}`;
}

/** Tables nested deeper than this in table cells are refused: Word itself stops well before. */
const MAX_TABLE_NESTING = 64;

/** Containers whose text the model does not hold, named for a person, by element. */
const UNREAD_CONTAINERS: Record<string, string> = {
  'w:txbxContent': 'text boxes',
  'w:drawing': 'drawings',
  'w:pict': 'drawings',
  'w:object': 'embedded objects',
  'w:fldData': 'fields',
};

/**
 * Every character of <w:t> text in the body that a reader sees (changes
 * accepted), counted apart from the reader: with what the model took in, it
 * shows text the model does not hold.
 */
export function bodyTextChars(body: Element): {
  chars: number;
  containers: Set<string>;
  sample: string;
  /** the characters in text boxes, and one of their texts */
  boxed: { chars: number; sample: string };
} {
  let chars = 0;
  const containers = new Set<string>();
  let sample = '';
  const boxed = { chars: 0, sample: '' };
  const pending: Array<{ element: Element; container?: string }> = bodyGroups(body)
    .flat()
    .map((element) => ({ element }));
  for (let entry = pending.pop(); entry; entry = pending.pop()) {
    const { element, container } = entry;
    const name = element.nodeName;
    if (name === 'w:t') {
      const t = element.textContent ?? '';
      chars += t.length;
      if (container === 'text boxes') {
        boxed.chars += t.length;
        boxed.sample ||= t.trim();
        continue;
      }
      if (container && t.trim()) {
        containers.add(container);
        sample ||= t.trim();
      }
      continue;
    }
    if (DELETED_ELEMENTS.has(name) || HIDDEN_ELEMENTS.has(name)) continue;
    if (name === 'w:tr' && rowDeleted(element)) continue;
    if (name === 'w:tbl' && trackedAsDeleted(element)) continue;
    for (const child of childElements(element))
      pending.push({ element: child, container: UNREAD_CONTAINERS[name] ?? container });
  }
  return { chars, containers, sample, boxed };
}

/** Body elements that hold no text of their own, or none a reader sees: markers and ranges. */
const BODY_MARKERS = new Set([
  'w:sectPr',
  'w:bookmarkStart',
  'w:bookmarkEnd',
  'w:permStart',
  'w:permEnd',
  'w:proofErr',
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:moveFromRangeStart',
  'w:moveFromRangeEnd',
  'w:moveToRangeStart',
  'w:moveToRangeEnd',
  'w:customXmlInsRangeStart',
  'w:customXmlInsRangeEnd',
  'w:customXmlDelRangeStart',
  'w:customXmlDelRangeEnd',
]);
/** Body elements read as blocks. */
const BODY_BLOCKS = new Set(['w:p', 'w:tbl', 'w:sdt', 'w:customXml']);

/**
 * A notice naming body content the model cannot read: a document embedded
 * whole (w:altChunk, its text in another part), or an element of a kind the
 * reader does not know. Never passed over in silence.
 */
function unknownContentNotice(body: Element): string | undefined {
  const kinds = new Map<string, number>();
  for (const child of childElements(body)) {
    const name = child.nodeName;
    if (BODY_BLOCKS.has(name) || BODY_MARKERS.has(name)) continue;
    const kind = name === 'w:altChunk' ? 'embedded document (altChunk)' : `element “${name}”`;
    kinds.set(kind, (kinds.get(kind) ?? 0) + 1);
  }
  if (!kinds.size) return undefined;
  const list = [...kinds].map(
    ([kind, n]) =>
      `${n} ${kind.startsWith('embedded') && n > 1 ? 'embedded documents (altChunk)' : kind}`,
  );
  return `Some content is not compared or merged: ${listOf(list)}. Changes to it are not shown, and a merge keeps the version it comes from as it is.`;
}

/** “, such as “…”” for a sample text, or nothing. */
const suchAs = (sample: string): string =>
  sample ? `, such as “${sample.length > 40 ? `${sample.slice(0, 40)}…` : sample}”` : '';

/**
 * The notices when the body holds visible text the model does not, naming
 * where it is: a text box's apart, which is compared with the paragraph that
 * holds it, and the rest, which is not compared.
 */
function unreadTextNotices(body: Element, read: number): string[] {
  const { chars, containers, sample, boxed } = bodyTextChars(body);
  const out: string[] = [];
  if (boxed.chars) {
    // no count, which an edit changes: one sentence for every version of the document
    const boxSample = suchAs(boxed.sample).replace(/^, (.*)$/, ' ($1)');
    out.push(
      `Text in text boxes is not compared word by word${boxSample}. A change to it is named as the text in text boxes of the paragraph that holds the box, and a merge takes that paragraph from the side that changed it.`,
    );
  }
  const unread = chars - boxed.chars - read;
  if (unread > 0) {
    const where = containers.size ? ` in ${[...containers].join(' and ')}` : '';
    out.push(
      `Some text${where} is not compared or merged: ${unread} characters${suchAs(sample)}. Changes to it are not shown, and a merge keeps Main’s.`,
    );
  }
  return out;
}

export async function parseDocx(
  buf: Buffer | Uint8Array,
  options?: ReadOptions,
): Promise<DocModel> {
  return oneAtATime(async () => {
    const limits = limitsOf(options);
    const { body, verified } = await loadDocx(buf, limits);
    const model = modelFromBody(body, limits, verified);
    // a merge that wrote these bytes finds its verdict on them by them (its self-check)
    noteReadFrom(model, buf);
    return model;
  });
}
