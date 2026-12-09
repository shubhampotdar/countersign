/**
 * Reading and writing the <sheetData> of a worksheet part as text: the rows
 * and cells as they are in the file (so untouched ones are copied byte for
 * byte), and the XML for a cell written from the model.
 */
import { attributesOf, escapeXml } from '../common/xml';
import { colToLetters, lettersToCol } from './a1';
import { isEmptyCell, type CellModel, type CellValue, type SheetModel } from './types';
import { dateToSerial } from './values';

/** A <c> element as it is in the file. */
export interface XmlCell {
  r: number;
  c: number;
  /** the attribute text of the start tag, leading space included */
  attrText: string;
  /** the element's content; null for an empty element */
  inner: string | null;
  raw: string;
}

/** A <row> element as it is in the file. */
export interface XmlRow {
  r: number;
  attrText: string;
  cells: XmlCell[];
  raw: string;
}

/** Where the <sheetData> element is in a worksheet part, and its content. */
export interface SheetDataSpan {
  start: number;
  end: number;
  inner: string;
}

const SHEET_DATA = /<sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/sheetData>)/;
const ROW_ELEMENT = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
const CELL_ELEMENT = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g;
const CELL_ADDRESS = /^([A-Z]+)(\d+)$/;

export function findSheetData(xml: string): SheetDataSpan | null {
  const match = SHEET_DATA.exec(xml);
  if (!match) return null;
  return { start: match.index, end: match.index + match[0].length, inner: match[1] ?? '' };
}

/** The worksheet part with its <sheetData> replaced by `inner`. */
export function replaceSheetData(xml: string, span: SheetDataSpan, inner: string): string {
  return xml.slice(0, span.start) + `<sheetData>${inner}</sheetData>` + xml.slice(span.end);
}

/** The cells of one row's content; null when there is anything else between them. */
function parseCells(content: string, r: number): XmlCell[] | null {
  const cells: XmlCell[] = [];
  let lastCol = 0;
  let consumed = 0;
  for (const match of content.matchAll(CELL_ELEMENT)) {
    if (content.slice(consumed, match.index).trim()) return null;
    consumed = match.index + match[0].length;
    const attributes = attributesOf(match[1]);
    // a cell without an address follows the previous one
    let c = lastCol + 1;
    if (attributes.r) {
      const address = CELL_ADDRESS.exec(attributes.r);
      if (!address) return null;
      c = lettersToCol(address[1]);
    }
    lastCol = c;
    cells.push({ r, c, attrText: match[1], inner: match[3] ?? null, raw: match[0] });
  }
  if (content.slice(consumed).trim()) return null;
  return cells;
}

/**
 * The rows and cells of a <sheetData> content; null when it holds anything
 * this writer does not understand (it then refuses rather than guess).
 */
export function parseSheetData(inner: string): XmlRow[] | null {
  const rows: XmlRow[] = [];
  let lastRow = 0;
  let consumed = 0;
  for (const match of inner.matchAll(ROW_ELEMENT)) {
    if (inner.slice(consumed, match.index).trim()) return null;
    consumed = match.index + match[0].length;
    const attributes = attributesOf(match[1]);
    // a row without a number follows the previous one
    const r = attributes.r ? parseInt(attributes.r, 10) : lastRow + 1;
    lastRow = r;
    const content = match[3];
    let cells: XmlCell[] = [];
    if (content !== undefined) {
      const parsed = parseCells(content, r);
      if (!parsed) return null;
      cells = parsed;
    }
    rows.push({ r, attrText: match[1], cells, raw: match[0] });
  }
  if (inner.slice(consumed).trim()) return null;
  return rows;
}

export interface FormulaInfo {
  /** 'shared' or 'array' for formulas that span several cells */
  type?: string;
  /** shared formula group index */
  si?: string;
  ref?: string;
}

/** The attributes of a cell's <f> element; null when the cell has no formula. */
export function formulaInfo(cell: XmlCell): FormulaInfo | null {
  if (!cell.inner) return null;
  const match = /<f\b([^>]*)/.exec(cell.inner);
  if (!match) return null;
  const attributes = attributesOf(match[1]);
  return { type: attributes.t, si: attributes.si, ref: attributes.ref };
}

/** Set (or remove with null) one attribute in an attribute string, keeping the others in order. */
export function setAttribute(text: string, name: string, value: string | null): string {
  const pattern = new RegExp(`(\\s)${name.replace(/[.:]/g, '\\$&')}\\s*=\\s*"[^"]*"`);
  if (pattern.test(text)) {
    if (value === null) return text.replace(pattern, '');
    return text.replace(pattern, `$1${name}="${value}"`);
  }
  return value === null ? text : `${text} ${name}="${value}"`;
}

/** The style index of a cell (its `s` attribute), from the attribute text of its start tag. */
export function styleIndexOf(attrText: string): string | undefined {
  return attributesOf(attrText).s;
}

/** The style index of the cell in column `c` of a row as stored. */
export function styleIndexAt(row: XmlRow | undefined, c: number): string | undefined {
  return styleIndexOf(row?.cells.find((cell) => cell.c === c)?.attrText ?? '');
}

function numberText(n: number): string {
  return Number.isFinite(n) ? String(n) : '0';
}

/** The cell type attribute and the <v> text for a value; a string is inline unless a formula computed it. */
function valueParts(value: CellValue, isFormula: boolean): { type: string | null; text: string } {
  if (value === null || value === undefined) return { type: null, text: '' };
  if (typeof value === 'number') return { type: null, text: numberText(value) };
  if (typeof value === 'boolean') return { type: 'b', text: value ? '1' : '0' };
  if (typeof value === 'string') return { type: isFormula ? 'str' : 'inlineStr', text: value };
  if ('error' in value) return { type: 'e', text: value.error };
  return { type: null, text: numberText(dateToSerial(new Date(value.date))) };
}

/**
 * XML for one cell. `keepAttrs` carries attributes to preserve (the style
 * index, and others when the formula is unchanged); the address and type are
 * always written afresh.
 */
export function cellXml(address: string, cell: CellModel | undefined, keepAttrs: string): string {
  const kept = setAttribute(setAttribute(keepAttrs, 'r', null), 't', null).trim();
  const attrs = ` r="${address}"${kept ? ' ' + kept : ''}`;
  if (!cell || isEmptyCell(cell)) return `<c${attrs}/>`;
  const hasValue = cell.value !== null && cell.value !== undefined;
  const { type, text } = valueParts(cell.value, !!cell.formula);
  const typeAttr = type ? ` t="${type}"` : '';
  if (cell.formula) {
    const cached = hasValue ? `<v>${escapeXml(text)}</v>` : '';
    return `<c${attrs}${typeAttr}><f>${escapeXml(cell.formula)}</f>${cached}</c>`;
  }
  if (type === 'inlineStr')
    return `<c${attrs}${typeAttr}><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`;
  return `<c${attrs}${typeAttr}><v>${escapeXml(text)}</v></c>`;
}

/** A <row> element with the given attribute text and cells. */
export function rowXml(attrText: string, body: string): string {
  return `<row${attrText.startsWith(' ') ? attrText : ' ' + attrText}>${body}</row>`;
}

/** Row attributes for a row written at `r`: the number set, `spans` dropped (it would be stale). */
export function rowAttributes(attrText: string, r: number): string {
  return setAttribute(setAttribute(attrText, 'r', String(r)), 'spans', null);
}

/** Set the sheet's <dimension> to the used range of the result. */
export function updateDimension(xml: string, sheet: SheetModel): string {
  if (!sheet.rowCount || !sheet.colCount) return xml;
  return xml.replace(
    /<dimension\b([^>]*?)ref="([^"]*)"/,
    (_match, before: string) =>
      `<dimension${before}ref="A1:${colToLetters(sheet.colCount)}${sheet.rowCount}"`,
  );
}
