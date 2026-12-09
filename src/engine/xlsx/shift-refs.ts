/**
 * Shifting the addresses stored outside the cells when rows move, the way
 * Excel does on a row insert or delete: merged cells, conditional formats,
 * data validation, hyperlinks and the autofilter in the sheet itself; drawing
 * anchors; chart series and defined names that point at the sheet.
 */
import { escapeXml, unescapeXml } from '../common/xml';
import type { AxisMap } from './formula';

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

/** Shift every stored address in a worksheet part whose rows moved. */
export function shiftSheetRanges(xml: string, sheet: string, shift: ShiftRefs): string {
  let out = xml;
  for (const [element, attribute] of RANGE_ATTRIBUTES) {
    out = out.replace(
      new RegExp(`(<${element}\\b[^>]*?\\s${attribute}=")([^"]*)(")`, 'g'),
      (_match, before: string, ranges: string, after: string) =>
        `${before}${shiftRangeList(ranges, sheet, shift)}${after}`,
    );
  }
  // a merged range that was deleted entirely goes
  out = out.replace(/<mergeCell\b[^>]*ref=""[^>]*\/>/g, '');
  // formulas of conditional formats and data validation
  out = out.replace(
    /(<(?:formula|formula1|formula2)>)([\s\S]*?)(<\/(?:formula|formula1|formula2)>)/g,
    (_match, open: string, text: string, close: string) =>
      `${open}${escapeXml(shift(unescapeXml(text), sheet))}${close}`,
  );
  // keep the count right after removals
  out = out.replace(
    /<mergeCells\b([^>]*?)count="\d+"([^>]*)>([\s\S]*?)<\/mergeCells>/,
    (_match, before: string, after: string, inner: string) => {
      const count = (inner.match(/<mergeCell\b/g) ?? []).length;
      return count ? `<mergeCells${before}count="${count}"${after}>${inner}</mergeCells>` : '';
    },
  );
  return out;
}

/**
 * Move the row anchors of pictures and charts in a drawing part. Anchors are
 * 0-based; an anchor on a deleted row keeps its number.
 */
export function shiftDrawingAnchors(xml: string, rows: AxisMap): string {
  return xml.replace(
    /(<xdr:(?:from|to)>[\s\S]*?<xdr:row>)(\d+)(<\/xdr:row>)/g,
    (_match, before: string, anchor: string, after: string) => {
      const row = Number(anchor) + 1;
      const moved = rows.get(row) ?? row;
      return `${before}${moved - 1}${after}`;
    },
  );
}

/** Shift the series references (<c:f>) of a chart part. */
export function shiftChartFormulas(xml: string, shift: ShiftRefs): string {
  return xml.replace(
    /<c:f>([\s\S]*?)<\/c:f>/g,
    (_match, text: string) => `<c:f>${escapeXml(shift(unescapeXml(text), NO_SHEET))}</c:f>`,
  );
}

/** Shift the defined names of a workbook part. */
export function shiftDefinedNames(xml: string, shift: ShiftRefs): string {
  return xml.replace(
    /(<definedName\b[^>]*>)([\s\S]*?)(<\/definedName>)/g,
    (_match, open: string, text: string, close: string) =>
      `${open}${escapeXml(shift(unescapeXml(text), NO_SHEET))}${close}`,
  );
}
