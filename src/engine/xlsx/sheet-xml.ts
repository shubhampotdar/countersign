/**
 * Reading and writing the <sheetData> of a worksheet part as text: the rows
 * and cells as they are in the file (so untouched ones are copied byte for
 * byte), and the XML for a cell written from the model. The part is read
 * through the engine's scanner (`XmlText`), never by pattern.
 */
import { attributesOf, escapeXml, setAttribute } from '../common/xml';
import { XmlText, type Splice, type XmlElement } from '../common/xml-edit';
import { colToLetters, lettersToCol } from './a1';
import { isEmptyCell, type CellModel, type CellValue, type SheetModel } from './types';
import { dateToSerial } from './values';
import { runsXml } from './rich-text';
import { encodeOoxmlText } from './ooxml-text';

export { setAttribute };

export interface FormulaInfo {
  /** 'shared', 'array' or 'dataTable' for formulas that span several cells */
  type?: string;
  /** shared formula group index */
  si?: string;
  ref?: string;
}

/**
 * How to move a cell as it is written: everything not named here is kept
 * byte for byte (its style, cm and vm, attributes the engine has never seen,
 * the <f> element's own attributes, rich or inline text).
 */
export interface CellMove {
  /** its new address */
  address: string;
  /** the text of its <f>, moved; absent keeps it */
  formulaText?: string;
  /** attributes of its <f> to set, or remove with null (ref, r1, r2) */
  formulaAttributes?: Record<string, string | null>;
  /** its whole <f> element, written in place of the one it has (a shared formula written out) */
  formulaElement?: string;
  /** a new cached value: the type attribute and the <v> text ('' removes <v>); absent keeps both */
  value?: { type: string | null; text: string };
}

/** Element text escaped as Excel writes a formula: quotes left as they are. */
const escapeText = (text: string): string =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** A <c> element as it is in the file. */
export class XmlCell {
  constructor(
    private readonly part: XmlText,
    private readonly element: XmlElement,
    readonly r: number,
    readonly c: number,
    /** the attribute text of the start tag, leading space included */
    readonly attrText: string,
    /** the attributes of its <f> element; null when the cell has no formula */
    readonly formula: FormulaInfo | null,
    private readonly f?: XmlElement,
    private readonly v?: XmlElement,
  ) {}

  /** the element as written */
  get raw(): string {
    return this.part.outer(this.element);
  }

  /** the text of its <f>, references decoded; null when it has none or it holds markup */
  get formulaText(): string | null {
    return this.f && !this.f.empty ? this.part.textOf(this.f) : null;
  }

  /** its cached value as written: the type attribute and the <v> text */
  get cached(): { type: string | null; text: string } {
    const text = this.v ? (this.part.textOf(this.v) ?? '') : '';
    return { type: attributesOf(this.attrText).t ?? null, text };
  }

  /** an attribute of its <f>, decoded */
  formulaAttribute(name: string): string | undefined {
    return this.f ? this.part.attribute(this.f, name) : undefined;
  }

  /** the cell as written, moved as `move` says and otherwise byte for byte */
  moved(move: CellMove): string {
    const { part, element } = this;
    const splices: Splice[] = [];
    let attrs = setAttribute(this.attrText, 'r', move.address);
    if (move.value) attrs = setAttribute(attrs, 't', move.value.type);
    const attrEnd = element.nameEnd + Buffer.byteLength(this.attrText);
    splices.push({
      from: element.nameEnd,
      to: attrEnd,
      text: attrs.startsWith(' ') || !attrs ? attrs : ` ${attrs}`,
    });
    const { f, v } = this;
    if (f && move.formulaElement !== undefined)
      splices.push({ from: f.start, to: f.end, text: move.formulaElement });
    else if (f) {
      if (move.formulaAttributes) {
        let fAttrs = part.attributeText(f);
        const fAttrEnd = f.nameEnd + Buffer.byteLength(fAttrs);
        for (const [name, value] of Object.entries(move.formulaAttributes))
          fAttrs = setAttribute(fAttrs, name, value === null ? null : escapeXml(value));
        splices.push({ from: f.nameEnd, to: fAttrEnd, text: fAttrs });
      }
      // a formula the move leaves as it was keeps its text as written (its escaping included)
      if (move.formulaText !== undefined && !f.empty && move.formulaText !== part.textOf(f))
        splices.push({ from: f.openEnd, to: f.closeStart, text: escapeText(move.formulaText) });
    }
    if (move.value) {
      const text = move.value.text;
      if (v)
        splices.push({
          from: v.start,
          to: v.end,
          text: text === '' ? '' : `<v>${escapeXml(text)}</v>`,
        });
      else if (text !== '' && !element.empty) {
        const at = f ? f.end : element.closeStart;
        splices.push({ from: at, to: at, text: `<v>${escapeXml(text)}</v>` });
      }
    }
    const out: string[] = [];
    let at = element.start;
    for (const splice of splices.toSorted((x, y) => x.from - y.from)) {
      out.push(part.slice(at, splice.from), splice.text);
      at = splice.to;
    }
    out.push(part.slice(at, element.end));
    return out.join('');
  }
}

/** A <row> element as it is in the file. */
export class XmlRow {
  constructor(
    private readonly part: XmlText,
    private readonly element: XmlElement,
    readonly r: number,
    readonly attrText: string,
    readonly cells: XmlCell[],
  ) {}

  /** the element as written */
  get raw(): string {
    return this.part.outer(this.element);
  }
}

/** The elements of a worksheet part the writers read or edit, by qualified name. */
const WORKSHEET_ELEMENTS = [
  'worksheet',
  'dimension',
  'sheetData',
  'row',
  'c',
  'f',
  'v',
  'mergeCells',
  'mergeCell',
  'conditionalFormatting',
  'cfRule',
  'cfvo',
  'dataValidations',
  'dataValidation',
  'hyperlinks',
  'hyperlink',
  'autoFilter',
  'formula',
  'formula1',
  'formula2',
  'drawing',
  'protectedRanges',
  'protectedRange',
  'ignoredErrors',
  'ignoredError',
  'cellWatches',
  'cellWatch',
  'rowBreaks',
  'colBreaks',
  'brk',
  'sortState',
  'sortCondition',
  'scenarios',
  'scenario',
  'inputCells',
  'dataConsolidate',
  'dataRefs',
  'dataRef',
  'pane',
];

/** The elements of a worksheet outside its rows and cells. */
const OUTSIDE_CELLS = WORKSHEET_ELEMENTS.filter((name) => !['row', 'c', 'f', 'v'].includes(name));

/** A worksheet part read once by the scanner. */
export class WorksheetText {
  readonly part: XmlText;
  /** the root, when it is <worksheet> */
  readonly root: XmlElement | undefined;

  /**
   * `cells` false leaves the rows and cells out of the index: what lies
   * outside <sheetData> costs a fraction of a sheet's cells (review 8, item 7).
   */
  constructor(xml: string | Buffer, maxDepth: number, cells = true) {
    this.part = new XmlText(xml, cells ? WORKSHEET_ELEMENTS : OUTSIDE_CELLS, maxDepth);
    const root = this.part.root();
    this.root = root?.name === 'worksheet' ? root : undefined;
  }

  /** A child of the root. */
  child(name: string): XmlElement | undefined {
    return this.root && this.part.childOf(this.root, name);
  }

  /** The children of the root with this name. */
  children(name: string): XmlElement[] {
    return this.root ? this.part.childrenOf(this.root, name) : [];
  }

  /**
   * The rows and cells of <sheetData>; null when there is none, or it holds
   * anything this writer does not understand (it then refuses rather than
   * guess): other markup between rows or cells, a row or column out of order
   * or out of range, or a cell whose address is not in its row.
   */
  rows(): XmlRow[] | null {
    const { part } = this;
    const sheetData = this.child('sheetData');
    if (!sheetData) return null;
    const rowElements = part.childrenOf(sheetData, 'row');
    if (!part.holdsOnly(sheetData, rowElements)) return null;
    const rows: XmlRow[] = [];
    let lastRow = 0;
    for (const rowElement of rowElements) {
      const attrText = part.attributeText(rowElement);
      // a row without a number follows the previous one
      const r = numberIn(attributesOf(attrText).r, lastRow + 1, MAX_ROW);
      if (r === null || r <= lastRow) return null;
      lastRow = r;
      const cells = this.cells(rowElement, r);
      if (!cells) return null;
      rows.push(new XmlRow(part, rowElement, r, attrText, cells));
    }
    return rows;
  }

  private cells(rowElement: XmlElement, r: number): XmlCell[] | null {
    const { part } = this;
    const cellElements = part.childrenOf(rowElement, 'c');
    if (!part.holdsOnly(rowElement, cellElements)) return null;
    const cells: XmlCell[] = [];
    let lastCol = 0;
    for (const cellElement of cellElements) {
      const attrText = part.attributeText(cellElement);
      const address = attributesOf(attrText).r;
      // a cell without an address follows the previous one
      let c = lastCol + 1;
      if (address !== undefined) {
        const parsed = CELL_ADDRESS.exec(address);
        if (!parsed || Number(parsed[2]) !== r) return null;
        c = lettersToCol(parsed[1]);
      }
      if (c <= lastCol || c > MAX_COLUMN) return null;
      lastCol = c;
      const f = part.childOf(cellElement, 'f');
      const v = part.childOf(cellElement, 'v');
      let formula: FormulaInfo | null = null;
      if (f) {
        const attributes = part.attributes(f);
        formula = { type: attributes.t, si: attributes.si, ref: attributes.ref };
      }
      cells.push(new XmlCell(part, cellElement, r, c, attrText, formula, f, v));
    }
    return cells;
  }

  /** The splice that replaces <sheetData> with one holding `inner`. */
  sheetDataSplice(inner: string): Splice | null {
    const sheetData = this.child('sheetData');
    if (!sheetData) return null;
    return {
      from: sheetData.start,
      to: sheetData.end,
      text: inner ? `<sheetData>${inner}</sheetData>` : '<sheetData/>',
    };
  }

  /**
   * The splice that sets the sheet's <dimension> to the used range of the
   * result, from A1. On a sheet whose rows and columns did not move
   * (`moved` false) the dimension is kept unless the cells now pass it.
   */
  dimensionSplice(sheet: SheetModel, moved = true): Splice | null {
    const dimension = this.child('dimension');
    if (!dimension || !sheet.rowCount || !sheet.colCount) return null;
    if (!moved) {
      const [, to = ''] = (this.part.attribute(dimension, 'ref') ?? '').split(':');
      const last = /^\$?([A-Z]{1,3})\$?(\d+)$/.exec(
        to || (this.part.attribute(dimension, 'ref') ?? ''),
      );
      if (last && Number(last[2]) >= sheet.rowCount && lettersToCol(last[1]) >= sheet.colCount)
        return null;
    }
    return this.part.setAttribute(
      dimension,
      'ref',
      `A1:${colToLetters(sheet.colCount)}${sheet.rowCount}`,
    );
  }

  /** The relationship ids of the sheet's drawings. */
  drawingIds(): string[] {
    const ids: string[] = [];
    for (const drawing of this.children('drawing')) {
      const attributes = this.part.attributes(drawing);
      const id =
        attributes['r:id'] ??
        Object.entries(attributes).find(([name]) => name.endsWith(':id'))?.[1];
      if (id !== undefined) ids.push(id);
    }
    return ids;
  }
}

/** The last row and column a worksheet can have. */
const MAX_ROW = 1_048_576;
const MAX_COLUMN = 16_384;
const CELL_ADDRESS = /^([A-Z]{1,3})([1-9]\d{0,6})$/;
const ROW_NUMBER = /^[1-9]\d{0,6}$/;

/** A row number as written, `otherwise` when absent; null when it is not one. */
function numberIn(text: string | undefined, otherwise: number, max: number): number | null {
  if (text === undefined) return otherwise <= max ? otherwise : null;
  if (!ROW_NUMBER.test(text)) return null;
  const n = Number(text);
  return n <= max ? n : null;
}

/** The attributes of a cell's <f> element; null when the cell has no formula. */
export function formulaInfo(cell: XmlCell): FormulaInfo | null {
  return cell.formula;
}

/** The style index of a cell (its `s` attribute), from the attribute text of its start tag. */
export function styleIndexOf(attrText: string): string | undefined {
  return attributesOf(attrText).s;
}

/** The style index of the cell in column `c` of a row as stored. */
/** Each row's cells by column, built once per row: a row is asked about many columns. */
const cellsByColumn = new WeakMap<XmlRow, Map<number, XmlCell>>();

export function styleIndexAt(row: XmlRow | undefined, c: number): string | undefined {
  if (!row) return styleIndexOf('');
  let byColumn = cellsByColumn.get(row);
  if (!byColumn) {
    byColumn = new Map(row.cells.map((cell) => [cell.c, cell]));
    cellsByColumn.set(row, byColumn);
  }
  return styleIndexOf(byColumn.get(c)?.attrText ?? '');
}

function numberText(n: number): string {
  return Number.isFinite(n) ? String(n) : '0';
}

/** The cell type attribute and the <v> text for a value; a string is inline unless a formula computed it, its text as SpreadsheetML stores it (ooxml-text.ts). */
export function valueParts(
  value: CellValue,
  isFormula: boolean,
  date1904: boolean,
): { type: string | null; text: string } {
  if (value === null || value === undefined) return { type: null, text: '' };
  if (typeof value === 'number') return { type: null, text: numberText(value) };
  if (typeof value === 'boolean') return { type: 'b', text: value ? '1' : '0' };
  if (typeof value === 'string')
    return { type: isFormula ? 'str' : 'inlineStr', text: encodeOoxmlText(value) };
  if ('error' in value) return { type: 'e', text: value.error };
  return { type: null, text: numberText(dateToSerial(new Date(value.date), date1904)) };
}

/**
 * XML for one cell. `keepAttrs` carries attributes to preserve (the style
 * index, and others when the formula is unchanged); the address and type are
 * always written afresh.
 */
/** A cell's XML; dates written as serial numbers of the workbook's date system (`date1904`). */
export function cellXml(
  address: string,
  cell: CellModel | undefined,
  keepAttrs: string,
  date1904: boolean,
): string {
  const kept = setAttribute(setAttribute(keepAttrs, 'r', null), 't', null).trim();
  const attrs = ` r="${address}"${kept ? ' ' + kept : ''}`;
  if (!cell || isEmptyCell(cell)) return `<c${attrs}/>`;
  const hasValue = cell.value !== null && cell.value !== undefined;
  const { type, text } = valueParts(cell.value, !!cell.formula, date1904);
  const typeAttr = type ? ` t="${type}"` : '';
  if (cell.formula) {
    const cached = hasValue ? `<v>${escapeXml(text)}</v>` : '';
    // an array formula keeps its form and range: Excel reads a plain one as a single value
    const open = cell.array ? `<f t="array" ref="${cell.spill ?? address}">` : '<f>';
    return `<c${attrs}${typeAttr}>${open}${escapeXml(cell.formula)}</f>${cached}</c>`;
  }
  if (type === 'inlineStr' && cell.runs)
    return `<c${attrs}${typeAttr}><is>${runsXml(cell.runs)}</is></c>`;
  if (type === 'inlineStr')
    return `<c${attrs}${typeAttr}><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`;
  return `<c${attrs}${typeAttr}><v>${escapeXml(text)}</v></c>`;
}

/** A <row> element with the given attribute text and cells. */
export function rowXml(attrText: string, body: string): string {
  const attributes = attrText.startsWith(' ') ? attrText : ' ' + attrText;
  // an empty row as Excel writes it
  return body ? `<row${attributes}>${body}</row>` : `<row${attributes}/>`;
}

/**
 * Row attributes for a row written at `r`: the number set, and `spans` (a
 * hint of the columns the row uses) kept only when `columns`, the columns
 * of its cells in a sheet whose columns did not move, are all inside it.
 */
export function rowAttributes(attrText: string, r: number, columns?: readonly number[]): string {
  const numbered = setAttribute(attrText, 'r', String(r));
  const spans = /\bspans="([^"]*)"/.exec(attrText)?.[1];
  if (spans === undefined || !columns) return setAttribute(numbered, 'spans', null);
  const ranges = spans
    .trim()
    .split(/\s+/)
    .map((span) => span.split(':').map(Number));
  const covered = columns.every((c) => ranges.some(([from, to = from]) => c >= from && c <= to));
  return covered ? numbered : setAttribute(numbered, 'spans', null);
}
