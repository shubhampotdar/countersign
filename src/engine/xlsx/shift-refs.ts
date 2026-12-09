/**
 * Shifting the addresses stored outside the cells when rows move, the way
 * Excel does on a row insert or delete: merged cells, conditional formats,
 * data validation, hyperlinks and the autofilter in the sheet itself; drawing
 * anchors; chart series and defined names that point at the sheet.
 */
import { must } from '../common/must';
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

/** A corner of a picture or chart: its cell (0-based) and offset into the cell. */
const ANCHOR_CORNER = /<xdr:(from|to)>([\s\S]*?)<\/xdr:\1>/g;
const ANCHOR_ROW = /<xdr:row>(\d+)<\/xdr:row>/;
const ANCHOR_ROW_OFFSET = /<xdr:rowOff>-?\d+<\/xdr:rowOff>/;

/**
 * Move the row anchors of pictures and charts in a drawing part, as Excel
 * does: a corner follows its row, and a corner on a deleted row moves to the
 * top of the first row after it that survives, so a picture over deleted rows
 * shrinks rather than covering rows it did not cover.
 */
export function shiftDrawingAnchors(xml: string, rows: AxisMap): string {
  return xml.replace(ANCHOR_CORNER, (corner: string, _tag: string, inner: string) => {
    const anchor = ANCHOR_ROW.exec(inner);
    if (!anchor) return corner;
    const row = Number(anchor[1]) + 1;
    const kept = rows.get(row);
    // rows after the last change always survive, so the search ends
    const moved = kept ?? must(rows.rangeStart(row, Number.MAX_SAFE_INTEGER), 'a row survives');
    let shifted = corner.replace(ANCHOR_ROW, `<xdr:row>${moved - 1}</xdr:row>`);
    if (kept === null) shifted = shifted.replace(ANCHOR_ROW_OFFSET, '<xdr:rowOff>0</xdr:rowOff>');
    return shifted;
  });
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
