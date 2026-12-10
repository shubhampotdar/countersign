/**
 * Shifting the addresses stored outside the cells when rows move, the way
 * Excel does on a row insert or delete: merged cells, conditional formats,
 * data validation, hyperlinks and the autofilter in the sheet itself; drawing
 * anchors; chart series and defined names that point at the sheet.
 */
import { DEFAULT_LIMITS } from '../common/limits';
import { must } from '../common/must';
import { escapeXml } from '../common/xml';
import { XmlText, type Splice, type XmlElement } from '../common/xml-edit';
import type { AxisMap } from './formula';
import { WorksheetText } from './sheet-xml';

/** Rewrites the references in a formula or range text written on sheet `ownSheet`. */
export type ShiftRefs = (text: string, ownSheet: string) => string;

/**
 * Chart series and defined names always name their sheet, so they are
 * shifted as if written on a sheet that cannot exist.
 */
export const NO_SHEET = '\u0000';

/** Shift a space-separated list of ranges; ranges that were deleted entirely are dropped. */
function shiftRangeList(list: string, sheet: string, shift: ShiftRefs): string {
  return list
    .split(/\s+/)
    .filter(Boolean)
    .map((range) => {
      const shifted = shift(range, sheet);
      return shifted.includes('#REF!') ? '' : shifted;
    })
    .filter(Boolean)
    .join(' ');
}

/** The elements of a worksheet part whose attribute holds ranges on the sheet. */
const RANGE_ATTRIBUTES: Array<[element: string, attribute: string]> = [
  ['mergeCell', 'ref'],
  ['conditionalFormatting', 'sqref'],
  ['dataValidation', 'sqref'],
  ['hyperlink', 'ref'],
  ['autoFilter', 'ref'],
];

/** The elements of a worksheet part whose text is a formula: those of conditional formats and data validation. */
const FORMULA_ELEMENTS = ['formula', 'formula1', 'formula2'];

/** The splice that puts `text`, escaped, in place of an element's text. */
function textSplice(element: XmlElement, text: string): Splice {
  return { from: element.openEnd, to: element.closeStart, text: escapeXml(text) };
}

/**
 * The edits that shift every stored address in a worksheet part whose rows
 * moved; null when a formula there holds markup other than text, so it
 * cannot be shifted safely.
 */
export function sheetRangeSplices(
  sheet: WorksheetText,
  name: string,
  shift: ShiftRefs,
): Splice[] | null {
  const { part } = sheet;
  const splices: Splice[] = [];
  const goneMerges = new Set<XmlElement>();
  for (const [elementName, attribute] of RANGE_ATTRIBUTES) {
    for (const element of part.named(elementName)) {
      const ranges = part.attribute(element, attribute);
      if (ranges === undefined) continue;
      const shifted = shiftRangeList(ranges, name, shift);
      // a merged range that was deleted entirely goes
      if (elementName === 'mergeCell' && !shifted) goneMerges.add(element);
      else if (shifted !== ranges) splices.push(part.setAttribute(element, attribute, shifted));
    }
  }
  // keep the count of merged ranges right after removals, and drop a list left empty
  for (const list of part.named('mergeCells')) {
    const merges = part.childrenOf(list, 'mergeCell');
    const kept = merges.filter((merge) => !goneMerges.has(merge));
    if (kept.length === merges.length) continue;
    if (!kept.length) {
      splices.push({ from: list.start, to: list.end, text: '' });
      for (const merge of merges) goneMerges.delete(merge);
      continue;
    }
    if (part.attribute(list, 'count') !== undefined)
      splices.push(part.setAttribute(list, 'count', String(kept.length)));
  }
  for (const merge of goneMerges) splices.push({ from: merge.start, to: merge.end, text: '' });
  for (const elementName of FORMULA_ELEMENTS) {
    for (const element of part.named(elementName)) {
      if (element.empty) continue;
      const text = part.textOf(element);
      if (text === null) return null;
      const shifted = shift(text, name);
      if (shifted !== text) splices.push(textSplice(element, shifted));
    }
  }
  return splices;
}

/** Shift every stored address in a worksheet part whose rows moved; null as for `sheetRangeSplices`. */
export function shiftSheetRanges(
  xml: string,
  sheet: string,
  shift: ShiftRefs,
  maxDepth = DEFAULT_LIMITS.depth,
): string | null {
  const worksheet = new WorksheetText(xml, maxDepth);
  const splices = sheetRangeSplices(worksheet, sheet, shift);
  return splices && worksheet.part.spliced(splices);
}

/** Matched whole: a row number or offset, as a drawing stores it. */
const DIGITS = /^-?\d{1,10}$/;

/**
 * Move the row anchors of pictures and charts in a drawing part, as Excel
 * does: a corner follows its row, and a corner on a deleted row moves to the
 * top of the first row after it that survives, so a picture over deleted rows
 * shrinks rather than covering rows it did not cover. A corner is a <from> or
 * <to> holding a <row> and a <rowOff>, in any prefix; one whose row is not a
 * number stays as it is.
 */
export function shiftDrawingAnchors(
  xml: string,
  rows: AxisMap,
  maxDepth = DEFAULT_LIMITS.depth,
): string {
  const part = new XmlText(xml, ['*:from', '*:to', '*:row', '*:rowOff'], maxDepth);
  const splices: Splice[] = [];
  for (const corner of part.elements) {
    if (!part.matches(corner, '*:from') && !part.matches(corner, '*:to')) continue;
    const row = part.childOf(corner, '*:row');
    const text = row && part.textOf(row);
    if (!row || !text || !DIGITS.test(text) || text.startsWith('-')) continue;
    const at = Number(text) + 1;
    const kept = rows.get(at);
    // rows after the last change always survive, so the search ends
    const moved = kept ?? must(rows.rangeStart(at, Number.MAX_SAFE_INTEGER), 'a row survives');
    if (moved !== at) splices.push(textSplice(row, String(moved - 1)));
    const offset = part.childOf(corner, '*:rowOff');
    const offsetText = offset && part.textOf(offset);
    if (kept === null && offset && offsetText && DIGITS.test(offsetText) && offsetText !== '0')
      splices.push(textSplice(offset, '0'));
  }
  return splices.length ? part.spliced(splices) : xml;
}

/** Shift the series references of a chart part (its <f> elements, in any prefix); null when one holds markup other than text. */
export function shiftChartFormulas(
  xml: string,
  shift: ShiftRefs,
  maxDepth = DEFAULT_LIMITS.depth,
): string | null {
  return shiftTexts(new XmlText(xml, ['*:f'], maxDepth), '*:f', shift);
}

/** Shift the defined names of a workbook part; null when one holds markup other than text. */
export function shiftDefinedNames(
  xml: string,
  shift: ShiftRefs,
  maxDepth = DEFAULT_LIMITS.depth,
): string | null {
  return shiftTexts(new XmlText(xml, ['definedName'], maxDepth), 'definedName', shift);
}

/** The part with the text of every element named `name` shifted as written on no sheet. */
function shiftTexts(part: XmlText, name: string, shift: ShiftRefs): string | null {
  const splices: Splice[] = [];
  for (const element of part.elements) {
    if (!part.matches(element, name) || element.empty) continue;
    const text = part.textOf(element);
    if (text === null) return null;
    const shifted = shift(text, NO_SHEET);
    if (shifted !== text) splices.push(textSplice(element, shifted));
  }
  return splices.length ? part.spliced(splices) : part.slice(0, part.bytes.length);
}
