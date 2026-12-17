/**
 * Counting what a workbook declares, in the engine's one scan of its XML
 * (`common/xml-scan.ts`), before ExcelJS reads it. ExcelJS creates an object
 * for every cell a sheet stores and for every cell of a merged range, a
 * column object for every column up to the last one used, and walks every
 * row up to the last when it writes; it checks every merged range against
 * all the others in its sheet. So a few bytes such as
 * `<mergeCell ref="A1:J1000000"/>` can cost it gigabytes or minutes. The
 * cells a sheet stores count towards the limit on cells, and the cells
 * merged ranges cover towards the same limit apart; the rows, columns and
 * merged ranges towards theirs. It would also create an entry for every
 * cell of a data validation's range and of a defined name's range, which a
 * template writes down whole columns (`G2:G1048576`): ExcelJS is not given
 * those (`ExcelJsSpans`), which the engine reads itself, so they cost
 * nothing and are not counted. A column format (`<col min="1" max="16384"/>`, what Excel writes
 * after formatting whole columns) would make ExcelJS build every column it
 * spans: in the copy ExcelJS is given, spans are clipped to the last column
 * the sheet's cells reach (`parserCopy`), so they cost nothing. It also copies a row's whole style
 * into every row that has one, keeps each theme as text, and holds every
 * shared string, inline string and formula as a string: styled rows, theme
 * bytes and that text count too, and every value of a style must be within
 * Excel's own maxima (`STYLE_MAXIMA`).
 *
 * Counting fails closed. A cell reference, a range or a column bound must be
 * spelled the way Excel writes it (upper-case letters, an optional `$`,
 * digits without leading zeros, within the sheet's 16,384 columns and
 * 1,048,576 rows, no references or other characters); any other spelling is
 * refused rather than guessed at.
 *
 * The parts counted are the ones ExcelJS reads: the workbook, shared strings
 * and styles at their exact paths, and the worksheets at theirs. ExcelJS finds
 * parts by patterns it does not anchor, so it would read
 * `a/xl/worksheets/sheet1.xml` as sheet 1: a part one of its patterns finds
 * anywhere but at that part's own path is refused (`decoyPart`, the server's
 * tenth look), and every pattern here is anchored. Parts no reader parses are
 * not scanned at all (`workbookReads`).
 */
// ExcelJS internals, by deep path: tests/engine/exceljs-pins.test.ts fails if an upgrade changes them
import colCache from 'exceljs/lib/utils/col-cache';
import DefinedNameXform from 'exceljs/lib/xlsx/xform/book/defined-name-xform';
import type { ScanProfile } from '../common/archive';
import { InvalidFileError } from '../common/errors';
import { checkLimit, type Limits } from '../common/limits';
import { escapeXml, setAttribute } from '../common/xml';
import { PACKAGE_RELATIONSHIPS } from '../common/namespaces';
import { readRelationships } from '../common/relationships';
import type { XmlAttributes, XmlHandler } from '../common/xml-scan';
import { MAX_COL, MAX_ROW } from './a1';

/** ExcelJS reads these parts at exactly these paths. */
export const WORKBOOK_PART = 'xl/workbook.xml';
const SHARED_STRINGS_PART = 'xl/sharedStrings.xml';
const STYLES_PART = 'xl/styles.xml';
/**
 * ExcelJS's own patterns for the parts it reads, unanchored as they are in its
 * reader (`lib/xlsx/xlsx.js`; tests/engine/exceljs-pins.test.ts holds them to it).
 */
export const EXCELJS_PART_PATTERNS: readonly RegExp[] = [
  /xl\/media\//,
  /xl\/theme\/([a-zA-Z0-9]+)[.]xml/,
  /xl\/worksheets\/sheet(\d+)[.]xml/,
  /xl\/worksheets\/_rels\/sheet(\d+)[.]xml.rels/,
  /xl\/media\/([a-zA-Z0-9]+[.][a-zA-Z0-9]{3,4})$/,
  /xl\/drawings\/([a-zA-Z0-9]+)[.]xml/,
  /xl\/(comments\d+)[.]xml/,
  /xl\/tables\/(table\d+)[.]xml/,
  /xl\/drawings\/_rels\/([a-zA-Z0-9]+)[.]xml[.]rels/,
  /xl\/drawings\/(vmlDrawing\d+)[.]vml/,
];

/** A pattern held to the whole name: from its start, and to its end unless it names a folder. */
function anchored(pattern: RegExp): RegExp {
  const source = pattern.source.endsWith('$') ? pattern.source.slice(0, -1) : pattern.source;
  return new RegExp(`^${source}${source.endsWith('\\/') ? '' : '$'}`);
}

const EXCELJS_PARTS_ANCHORED = EXCELJS_PART_PATTERNS.map(anchored);

/**
 * Whether ExcelJS would read the part as one of its own though it is not at
 * that part's path (`a/xl/worksheets/sheet1.xml`): what it reads could then
 * differ from what Excel opens. Only a part ExcelJS can be given counts: XML
 * by its extension, or one not XML at all (parse.ts `givenToExcelJs`), so
 * `xl/worksheets/sheet1.xml.bak`, which it never sees, is carried as bytes.
 */
export function decoyPart(name: string): boolean {
  const given = /\.(xml|rels|vml)$/i.test(name) || !/\.(xml|rels|vml)/i.test(name);
  return (
    given &&
    EXCELJS_PART_PATTERNS.some(
      (pattern, i) => pattern.test(name) && !EXCELJS_PARTS_ANCHORED[i].test(name),
    )
  );
}

/** Worksheet parts, at their own path. */
export const WORKSHEET_PART = anchored(EXCELJS_PART_PATTERNS[2]);
/** Theme parts, which ExcelJS keeps as text, at their own path. */
export const THEME_PART = anchored(EXCELJS_PART_PATTERNS[1]);

/**
 * The XML parts a workbook's readers and writers parse: ExcelJS's parts
 * (anchored: one elsewhere is refused, `decoyPart`), and the parts the patch
 * writer and the stamp read. Every other XML part (custom XML, the calculation
 * chain, pivot tables, external links...) is carried as verified bytes and
 * never given to a parser. A reader added for another part must add it here.
 */
const READ_PARTS: RegExp[] = [
  /^\[Content_Types\][.]xml$/,
  /[.]rels$/i,
  /^docProps\/(app|core|custom)[.]xml$/,
  /^xl\/workbook[.]xml$/,
  /^xl\/sharedStrings[.]xml$/,
  /^xl\/styles[.]xml$/,
  ...EXCELJS_PARTS_ANCHORED,
  /^xl\/drawings\//,
  // the patch writer shifts chart series and checks pivot caches
  /^xl\/charts\/chart\d*[.]xml$/,
  /^xl\/pivotCache\/pivotCacheDefinition\d*[.]xml$/,
];

/** Whether a workbook reader or writer parses the part. */
export function workbookReads(name: string): boolean {
  return READ_PARTS.some((pattern) => pattern.test(name));
}

const attribute = (name: string, value: string | undefined) =>
  value === undefined ? '' : ` ${name}="${escapeXml(value)}"`;

/** A relationships part written with no prefixes, holding what reading it by namespace found. */
function plainRelationships(content: Buffer, depth: number): Buffer {
  const { relationships } = readRelationships(
    content.toString('utf8').replace(/^\uFEFF/, ''),
    depth,
  );
  return Buffer.from(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PACKAGE_RELATIONSHIPS}">${relationships
      .map(
        (rel) =>
          `<Relationship${attribute('Id', rel.id)}${attribute('Type', rel.type)}${attribute('Target', rel.target)}${attribute('TargetMode', rel.mode)}/>`,
      )
      .join('')}</Relationships>`,
    'utf8',
  );
}

/**
 * Excel's own maxima for what a style holds. A value past them is one Excel
 * never writes, and ExcelJS copies a row's whole style into every row that
 * has one, so each is refused rather than copied.
 */
export const STYLE_MAXIMA = {
  /** characters in a font name */
  fontName: 31,
  /** characters in a colour, `AARRGGBB` */
  rgb: 8,
  /** stops in a gradient fill (Excel writes two or three) */
  gradientStops: 16,
  /** characters in any other value of the styles part; a number format is bounded by `formatLength` */
  value: 255,
};

/** ExcelJS expands a defined name's range only when it matches this (its `rangeRegexp`). */
const EXPANDED_NAME_RANGE = /[$](\w+)[$](\d+)(:[$](\w+)[$](\d+))?/;

const unreadable = (): InvalidFileError =>
  new InvalidFileError(
    'unsafe',
    'The workbook gives a cell, range or column in a form Excel does not write, so the engine cannot tell how much it holds.',
  );

interface Cell {
  row: number;
  col: number;
}

/** A rectangle of cells. */
interface Area {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

const DOLLAR = 0x24;
const ZERO = 0x30;
const NINE = 0x39;
const LETTER_A = 0x41;
const LETTER_Z = 0x5a;

/**
 * A whole number as Excel writes a row or column bound (no sign, no leading
 * zero, at most seven digits), from `from` to the end of `text`; -1 for
 * anything else. A loop, not a pattern: it runs for every row and cell.
 */
function wholeNumber(text: string, from = 0): number {
  const length = text.length - from;
  if (length < 1 || length > 7 || text.charCodeAt(from) === ZERO) return -1;
  let n = 0;
  for (let i = from; i < text.length; i++) {
    const code = text.charCodeAt(i);
    if (code < ZERO || code > NINE) return -1;
    n = n * 10 + (code - ZERO);
  }
  return n;
}

/** A cell reference as Excel writes it: up to three capitals and a row, each with an optional `$`. */
function cellOf(text: string | undefined): Cell | undefined {
  if (text === undefined) return undefined;
  let i = text.charCodeAt(0) === DOLLAR ? 1 : 0;
  const letters = i;
  let col = 0;
  for (
    let code = text.charCodeAt(i);
    code >= LETTER_A && code <= LETTER_Z;
    code = text.charCodeAt(++i)
  )
    col = col * 26 + (code - LETTER_A + 1);
  if (i === letters || i - letters > 3) return undefined;
  if (text.charCodeAt(i) === DOLLAR) i++;
  const row = wholeNumber(text, i);
  return row >= 1 && row <= MAX_ROW && col <= MAX_COL ? { row, col } : undefined;
}

/** A cell or a rectangle, spelled as Excel spells them. */
function areaOf(text: string): Area {
  const parts = text.split(':');
  if (parts.length === 1) {
    const cell = cellOf(parts[0]);
    if (!cell) throw unreadable();
    return { top: cell.row, left: cell.col, bottom: cell.row, right: cell.col };
  }
  if (parts.length !== 2) throw unreadable();
  const first = cellOf(parts[0]);
  const last = cellOf(parts[1]);
  if (!first || !last) throw unreadable();
  return {
    top: Math.min(first.row, last.row),
    left: Math.min(first.col, last.col),
    bottom: Math.max(first.row, last.row),
    right: Math.max(first.col, last.col),
  };
}

function cellsIn(area: Area): number {
  return (area.bottom - area.top + 1) * (area.right - area.left + 1);
}

/** How many times `for (i = from; i <= to; i++)` runs, as ExcelJS's loops would. */
function iterations(from: number | undefined, to: number | undefined): number {
  if (from === undefined || to === undefined) return 0;
  // comparisons with NaN are false, so such a loop never runs; one with an infinite bound never ends
  return to >= from ? to - from + 1 : 0;
}

/**
 * The cells ExcelJS would create for a defined name whose text is `text`,
 * read with ExcelJS's own code: why ExcelJS is not given the defined names
 * (`ExcelJsSpans`). Not a number, or infinite, for a range whose bounds
 * overflow.
 */
export function definedNameCells(text: string): number {
  const xform = new DefinedNameXform();
  xform.parseOpen({ name: 'definedName', attributes: {} });
  xform.parseText(text);
  xform.parseClose('definedName');
  let cells = 0;
  for (const range of xform.model.ranges) {
    if (!EXPANDED_NAME_RANGE.test(range.split('!').pop() ?? '')) continue;
    const location = colCache.decodeEx(range);
    cells += location.top
      ? iterations(location.top, location.bottom) * iterations(location.left, location.right)
      : 1;
  }
  return cells;
}

/** What the workbook declares so far, all parts together. */
class Totals {
  sheets = 0;
  /** the cells the sheets store (`<c>`), empty ones with a format included: each one ExcelJS holds */
  cells = 0;
  rows = 0;
  columns = 0;
  mergedRanges = 0;
  /**
   * The cells merged ranges cover. ExcelJS makes a cell object for each,
   * as it does for a stored cell, so they are held to the same limit, but
   * apart: a merged range is not cells a workbook stores.
   */
  mergedCells = 0;

  constructor(readonly limits: Limits) {}

  styledRows = 0;
  text = 0;

  add(
    code: 'sheets' | 'rows' | 'styledRows' | 'columns' | 'mergedRanges' | 'text',
    n: number,
  ): void {
    this[code] += n;
    checkLimit(this.limits, code, this[code]);
  }

  addMerged(n: number): void {
    this.mergedCells += n;
    checkLimit(this.limits, 'cells', this.mergedCells);
  }

  /** One stored cell: the common case, kept cheap. */
  addCell(): void {
    const limit = this.limits.cells;
    // a missing or non-numeric limit goes to the full check, which refuses it
    if (typeof limit !== 'number' || !(++this.cells <= limit))
      checkLimit(this.limits, 'cells', this.cells);
  }
}

/** A span of a part's bytes, `[start, end)`. */
export type Span = readonly [number, number];

/** A part's content without the spans given, which are in order and apart. */
export function withoutSpans(content: Buffer, spans: readonly Span[]): Buffer {
  const pieces: Buffer[] = [];
  let at = 0;
  for (const [start, end] of spans) {
    pieces.push(content.subarray(at, start));
    at = end;
  }
  pieces.push(content.subarray(at));
  return Buffer.concat(pieces);
}

/**
 * The elements ExcelJS is not given, as spans of each part (of the copy the
 * parsers get, `parserCopy`, where there is one). ExcelJS expands a data
 * validation's range and a defined name's range into an entry for every
 * cell they cover, so `<dataValidations sqref="A1:XFD1048576">` would cost
 * it billions; the engine reads and writes both itself (items-read.ts,
 * items-write.ts), and nothing reads ExcelJS's copy of them, so it gets the
 * worksheets without their `<dataValidations>` and the workbook without its
 * `<definedNames>`, and they cost it nothing.
 */
export type ExcelJsSpans = Map<string, Span[]>;

/**
 * Elements ExcelJS is not given, by the name it reads them by (its readers
 * match the qualified name, prefix included): `<x14:dataValidations>` in an
 * extension list, which it does not read, is left alone.
 */
const NOT_FOR_EXCELJS = new Set(['dataValidations', 'definedNames']);

/** The spans of the elements ExcelJS is not given, as a handler watching them finds them. */
class Withheld {
  readonly spans: [number, number][] = [];
  /** elements of those names open inside the one being withheld */
  private inside = 0;

  /** For `open`: whether the element is one ExcelJS is not given, and the mode to ask for its end. */
  open(attributes: XmlAttributes): 'ignore' | undefined {
    if (!NOT_FOR_EXCELJS.has(attributes.qualifiedName())) return undefined;
    if (this.inside > 0) {
      if (!attributes.isEmpty()) this.inside++;
      return attributes.isEmpty() ? undefined : 'ignore';
    }
    this.spans.push([attributes.tagStart(), attributes.tagEnd()]);
    if (attributes.isEmpty()) return undefined;
    this.inside = 1;
    return 'ignore';
  }

  /** For `close` of an element `open` asked about. */
  close(end: number): void {
    if (--this.inside === 0) {
      const last = this.spans.at(-1);
      if (last) last[1] = end;
    }
  }
}

/** A <col> element: its byte offsets (the end is the start tag's own for `<col/>`) and the columns it spans. */
interface ColSpan {
  start: number;
  nameEnd: number;
  tagEnd: number;
  end: number;
  empty: boolean;
  min: number;
  max: number;
}

/** One worksheet part: its cells, merged ranges and inline strings, how far it reaches, and its validations' span. */
class WorksheetCount implements XmlHandler {
  readonly names = new Set([
    'worksheet',
    'row',
    'c',
    'col',
    'mergeCell',
    'dataValidations',
    'is',
    'f',
  ]);
  /** the prefix of the worksheet's own elements: an anchor's <xdr:row> or <xdr:col> is not a row or column */
  private prefix: string | undefined;
  private lastRow = 0;
  private lastColumn = 0;
  /** the <col> elements, where they are in the part, for the copy ExcelJS is given */
  private readonly cols: ColSpan[] = [];
  /** the data validations, which ExcelJS is not given */
  readonly withheld = new Withheld();

  constructor(private readonly totals: Totals) {}

  private reach(row: number, col: number): void {
    if (row > this.lastRow) this.lastRow = row;
    if (col > this.lastColumn) this.lastColumn = col;
  }

  open(local: string, attributes: XmlAttributes): 'count' | 'ignore' | undefined {
    if (local === 'dataValidations') return this.withheld.open(attributes);
    const name = attributes.qualifiedName();
    const prefix = name.length > local.length ? name.slice(0, -local.length - 1) : '';
    if (local === 'worksheet' && this.prefix === undefined) {
      this.prefix = prefix;
      return undefined;
    }
    if (prefix !== (this.prefix ?? '')) return undefined;
    switch (local) {
      case 'row': {
        const row = wholeNumber(attributes.raw('r') ?? '');
        if (row < 1 || row > MAX_ROW) throw unreadable();
        if (row > this.lastRow) this.lastRow = row;
        // ExcelJS gives a row the style its `s` names, unless that reads as 0
        const style = attributes.raw('s');
        if (style !== undefined && style !== '0') this.totals.add('styledRows', 1);
        return undefined;
      }
      case 'c': {
        const cell = cellOf(attributes.raw('r'));
        if (!cell) throw unreadable();
        this.reach(cell.row, cell.col);
        this.totals.addCell();
        return undefined;
      }
      case 'col': {
        const min = wholeNumber(attributes.raw('min') ?? '');
        const max = wholeNumber(attributes.raw('max') ?? '');
        if (min < 1 || max < min || max > MAX_COL) throw unreadable();
        // ExcelJS builds a column for every one a span covers: spans are clipped to the cells' reach in its copy
        const empty = attributes.isEmpty();
        this.cols.push({
          start: attributes.tagStart(),
          nameEnd: attributes.nameEnd(),
          tagEnd: attributes.tagEnd(),
          end: attributes.tagEnd(),
          empty,
          min,
          max,
        });
        return empty ? undefined : 'ignore';
      }
      case 'mergeCell': {
        const area = areaOf(attributes.raw('ref') ?? '');
        this.reach(area.bottom, area.right);
        this.totals.add('mergedRanges', 1);
        this.totals.addMerged(cellsIn(area));
        return undefined;
      }
      case 'is':
      case 'f':
        return 'count';
      default:
        return undefined;
    }
  }

  close(
    local: string,
    length: number | string | undefined,
    _closeStart: number,
    end: number,
  ): void {
    if (local === 'col') {
      const col = this.cols.at(-1);
      if (col) col.end = end;
      return;
    }
    if (local === 'dataValidations') {
      this.withheld.close(end);
      return;
    }
    if (local === 'is') checkLimit(this.totals.limits, 'stringLength', length as number);
    this.totals.add('text', length as number);
  }

  /**
   * The part as the parsers are given it: every <col> span clipped to the
   * last column a cell or merged range reaches, and one wholly past it left
   * out (undefined when no span reaches past it); and the spans of the
   * validations in that copy.
   */
  clippedCopy(content: Buffer): { copy: Buffer | undefined; withheld: Span[] } {
    const reach = this.lastColumn;
    const spans = this.withheld.spans;
    if (!this.cols.some((col) => col.max > reach)) return { copy: undefined, withheld: spans };
    const pieces: Buffer[] = [];
    /** each change, by where it ends in the part, and how much longer it made the part */
    const changes: Array<{ end: number; delta: number }> = [];
    let at = 0;
    for (const col of this.cols) {
      if (col.max <= reach) continue;
      pieces.push(content.subarray(at, col.start));
      if (col.min <= reach) {
        const name = content.toString('latin1', col.start + 1, col.nameEnd);
        const attributes = content
          .toString('utf8', col.nameEnd, col.tagEnd - (col.empty ? 2 : 1))
          .trimEnd();
        const tag = Buffer.from(
          `<${name}${setAttribute(attributes, 'max', String(reach))}${col.empty ? '/>' : '>'}`,
          'utf8',
        );
        pieces.push(tag);
        changes.push({ end: col.tagEnd, delta: tag.length - (col.tagEnd - col.start) });
        at = col.tagEnd;
      } else {
        changes.push({ end: col.end, delta: col.start - col.end });
        at = col.end;
      }
    }
    pieces.push(content.subarray(at));
    // where an offset of the part is in the copy: moved by every change that ends before it
    const moved = (offset: number): number =>
      changes.reduce((sum, change) => (change.end <= offset ? sum + change.delta : sum), offset);
    return {
      copy: Buffer.concat(pieces),
      withheld: spans.map(([start, end]): Span => [moved(start), moved(end)]),
    };
  }

  /** The sheet is read: its reach counts towards the rows and columns. */
  finish(): void {
    this.totals.add('rows', this.lastRow);
    this.totals.add('columns', this.lastColumn);
  }
}

/**
 * The workbook part: its sheets, and the span of its defined names, which
 * ExcelJS is not given. Each name's text is read plainly (markup or a
 * character reference inside is refused), and a name whose range cannot be
 * counted, its bounds past any number, is refused: counting fails closed,
 * and Excel writes neither.
 */
function workbookCount(totals: Totals, withheld: Withheld): XmlHandler {
  return {
    names: new Set(['sheet', 'definedNames', 'definedName']),
    open(local, attributes) {
      if (local === 'sheet') totals.add('sheets', 1);
      if (local === 'definedName') return 'collect-plain';
      return local === 'definedNames' ? withheld.open(attributes) : undefined;
    },
    close(local, text, _closeStart, end) {
      if (local === 'definedNames') {
        withheld.close(end);
        return;
      }
      const cells = definedNameCells(text as string);
      if (!Number.isFinite(cells)) checkLimit(totals.limits, 'cells', cells);
    },
  };
}

/** Every shared string's length, each and together. */
function sharedStringsCount(totals: Totals): XmlHandler {
  return {
    names: new Set(['si']),
    open: () => 'count',
    close: (_, length) => {
      checkLimit(totals.limits, 'stringLength', length as number);
      totals.add('text', length as number);
    },
  };
}

const overStyleMaximum = (what: string): InvalidFileError =>
  new InvalidFileError(
    'unsupported',
    `The workbook's styles hold ${what} longer than Excel allows, which Excel never writes.`,
  );

/** Every number format's length, and every other value of a style within Excel's maxima. */
function stylesCount(limits: Limits): XmlHandler {
  let stops = 0;
  return {
    open(local, attributes) {
      if (local === 'numFmt') {
        checkLimit(limits, 'formatLength', attributes.text('formatCode')?.length ?? 0);
        return undefined;
      }
      if (local === 'gradientFill') stops = 0;
      else if (local === 'stop' && ++stops > STYLE_MAXIMA.gradientStops)
        throw overStyleMaximum('a gradient with more stops');
      if (attributes.count() === 0) return undefined;
      if (attributes.longest() > STYLE_MAXIMA.value) throw overStyleMaximum('a value');
      if (local === 'name' && (attributes.text('val')?.length ?? 0) > STYLE_MAXIMA.fontName)
        throw overStyleMaximum('a font name');
      if ((attributes.text('rgb')?.length ?? 0) > STYLE_MAXIMA.rgb)
        throw overStyleMaximum('a colour');
      return undefined;
    },
  };
}

/**
 * What a workbook's scan tells its reader: the cells the sheets store, and
 * the spans of each part ExcelJS is not given.
 */
export interface WorkbookCounted {
  writtenCells: number;
  excelJsSpans: ExcelJsSpans;
}

/**
 * Legacy VML (notes' boxes, form controls), which Excel writes as HTML more
 * than XML, a `<br>` left unclosed: when it is not well-formed it is carried
 * as it is and ExcelJS reads the workbook without it (parse.ts `loadExcel`).
 */
const LEGACY_VML = /\.vml$/i;

/**
 * The scan profile that enforces the workbook limits. `counted`, when given,
 * is told the cells the sheets store once each sheet is scanned, and the
 * spans ExcelJS is not given of each part.
 */
export function workbookSizeCheck(limits: Limits, counted?: WorkbookCounted): ScanProfile {
  const totals = new Totals(limits);
  let sheet: WorksheetCount | undefined;
  let scannedSheet: WorksheetCount | undefined;
  let names: Withheld | undefined;
  let themeBytes = 0;
  return {
    reads: workbookReads,
    carriedUnscanned: (name) => LEGACY_VML.test(name),
    part(name, size) {
      if (decoyPart(name))
        throw new InvalidFileError(
          'unsafe',
          `The workbook holds a part named “${name.slice(0, 200)}”, which a reader could take for one of the workbook's own, so what is compared could differ from what Excel opens. Save it again in Excel and upload the saved copy.`,
        );
      if (!THEME_PART.test(name)) return;
      themeBytes += size;
      checkLimit(limits, 'themeBytes', themeBytes);
    },
    handlerFor(name) {
      if (name === WORKBOOK_PART) {
        names = new Withheld();
        return workbookCount(totals, names);
      }
      if (name === SHARED_STRINGS_PART) return sharedStringsCount(totals);
      if (name === STYLES_PART) return stylesCount(limits);
      if (!WORKSHEET_PART.test(name)) return undefined;
      sheet = new WorksheetCount(totals);
      return sheet;
    },
    scanned() {
      sheet?.finish();
      if (counted) counted.writtenCells = totals.cells;
      scannedSheet = sheet;
      sheet = undefined;
    },
    parserCopy(name, content) {
      // ExcelJS reads the root relationships by prefix; it gets them as the engine read them, by
      // namespace (the server's eleventh look), written plainly
      if (name === '_rels/.rels') return plainRelationships(content, limits.depth);
      if (name === WORKBOOK_PART && names?.spans.length)
        counted?.excelJsSpans.set(name, names.spans);
      if (!scannedSheet) return undefined;
      const { copy, withheld } = scannedSheet.clippedCopy(content);
      if (withheld.length) counted?.excelJsSpans.set(name, withheld);
      scannedSheet = undefined;
      return copy;
    },
  };
}
