/**
 * Shifting the addresses stored outside the cells when rows move, the way
 * Excel does on a row insert or delete.
 *
 * Every place a workbook holds a reference, and what moves it. The patch
 * writer walks the sheet-level ones on every sheet, not only the edited one,
 * so a reference held on one sheet to rows of another moves too:
 *
 * - cells: formulas, shared formula ranges, array formula ranges, data table
 *   inputs (patch.ts, movedMainCells), on every sheet;
 * - in each worksheet part, here: merged cells; conditional formats and data
 *   validation (ranges and formulas, a formula re-based when its first cell
 *   goes); hyperlinks (range and location); the autofilter; protected
 *   ranges; ignored errors; watched cells; manual row breaks;
 * - in its extension list (shift-parts.ts, extensionSplices): x14
 *   conditional formats and data validation, sparklines;
 * - in its other parts (shift-parts.ts): tables (range, filter, sort),
 *   notes and threaded comments, comment boxes, drawings, embedded objects
 *   and form controls, pivot tables placed on it;
 * - in the workbook: defined names (print areas and titles among them),
 *   pivot cache sources, chart series (patch.ts).
 *
 * Not moved, as nothing breaks when they are stale: a sheet's selection and
 * scroll position.
 */
import { DEFAULT_LIMITS } from '../common/limits';
import { must } from '../common/must';
import { escapeXml, setAttribute as setAttributeText, unescapeXml } from '../common/xml';
import { XmlText, type Splice, type XmlElement } from '../common/xml-edit';
import { offsetFormula, type AxisMap } from './formula';
import { lettersToCol, toA1 } from './a1';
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
  ['protectedRange', 'sqref'],
  ['ignoredError', 'sqref'],
  ['cellWatch', 'r'],
  // a filter's sort, at the sheet's level or inside its filter
  ['sortState', 'ref'],
  ['sortCondition', 'ref'],
  // what-if scenarios: the cells they change
  ['scenarios', 'sqref'],
  ['inputCells', 'r'],
];

/** The lists holding those elements, whose count follows the elements they keep. */
const RANGE_LISTS: Array<[list: string, item: string]> = [
  ['mergeCells', 'mergeCell'],
  ['dataValidations', 'dataValidation'],
  ['hyperlinks', 'hyperlink'],
  ['protectedRanges', 'protectedRange'],
  ['ignoredErrors', 'ignoredError'],
  ['cellWatches', 'cellWatch'],
  ['scenario', 'inputCells'],
];

/** The elements of a worksheet part whose text is a formula: those of conditional formats and data validation. */
const FORMULA_ELEMENTS = ['formula', 'formula1', 'formula2'];

const TOP_LEFT = /^\$?([A-Z]{1,3})\$?(\d+)/i;

/**
 * A rule's formula is written relative to the top-left cell of its first
 * range. When that cell's row is deleted the rule now starts at another cell;
 * its formula, moved, is the formula as it read at that cell, so it is filled
 * there before its references are moved (Excel re-bases it the same way).
 * Returns the rule formula moved; `sqref` is the rule's range list as it was.
 */
export function shiftRuleFormula(
  text: string,
  sqref: string | undefined,
  sheet: string,
  shift: ShiftRefs,
): string {
  const ranges = sqref?.split(/\s+/).filter(Boolean) ?? [];
  const anchor = ranges.length ? TOP_LEFT.exec(ranges[0]) : null;
  if (!anchor) return shift(text, sheet);
  const [r0, c0] = [Number(anchor[2]), lettersToCol(anchor[1].toUpperCase())];
  if (!shift(`${anchor[1]}${r0}`, sheet).includes('#REF!')) return shift(text, sheet);
  // the first cell of the rule that survives, row by row: the formula as it read there, moved
  let tried = 0;
  for (const range of ranges) {
    const [from, to = from] = range.split(':');
    const a = TOP_LEFT.exec(from);
    const b = TOP_LEFT.exec(to);
    if (!a || !b) continue;
    const [c1, c2] = [lettersToCol(a[1].toUpperCase()), lettersToCol(b[1].toUpperCase())];
    for (let r = Number(a[2]); r <= Number(b[2]); r++)
      for (let c = c1; c <= c2; c++) {
        if (++tried > 10_000) return shift(text, sheet);
        if (!shift(toA1(r, c), sheet).includes('#REF!'))
          return shift(offsetFormula(text, r - r0, c - c0), sheet);
      }
  }
  return shift(text, sheet);
}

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
  // an element whose every range was deleted goes: Excel refuses an empty range list
  const gone = new Set<XmlElement>();
  for (const [elementName, attribute] of RANGE_ATTRIBUTES) {
    for (const element of part.named(elementName)) {
      const ranges = part.attribute(element, attribute);
      if (ranges === undefined) continue;
      const shifted = shiftRangeList(ranges, name, shift);
      // a merge left one cell high and wide is no merge: Excel drops it
      const oneCell = elementName === 'mergeCell' && /^(\$?[A-Z]+\$?\d+)(?::\1)?$/i.test(shifted);
      if (!shifted || oneCell) gone.add(element);
      else if (shifted !== ranges) splices.push(part.setAttribute(element, attribute, shifted));
    }
  }
  // keep each list's count right after removals, and drop a list left empty
  const removed = new Set<XmlElement>();
  for (const [listName, itemName] of RANGE_LISTS) {
    for (const list of part.named(listName)) {
      const items = part.childrenOf(list, itemName);
      const kept = items.filter((item) => !gone.has(item));
      if (kept.length === items.length) continue;
      if (!kept.length) {
        removed.add(list);
        for (const item of items) gone.delete(item);
        continue;
      }
      if (part.attribute(list, 'count') !== undefined)
        splices.push(part.setAttribute(list, 'count', String(kept.length)));
    }
  }
  for (const element of gone) removed.add(element);
  for (const element of removed) splices.push({ from: element.start, to: element.end, text: '' });
  const inRemoved = (element: XmlElement): boolean => {
    for (let up = element.parent; up; up = up.parent) if (removed.has(up)) return true;
    return false;
  };
  // a data consolidation's sources: ranges on the sheet each names (one without is a
  // defined name, one with a relationship is in another file: neither is a range here)
  for (const source of part.named('dataRef')) {
    const on = part.attribute(source, 'sheet');
    const range = part.attribute(source, 'ref');
    if (on === undefined || range === undefined || part.attribute(source, 'r:id') !== undefined)
      continue;
    const shifted = shiftRangeList(range, on, shift);
    if (shifted && shifted !== range) splices.push(part.setAttribute(source, 'ref', shifted));
  }
  // manual page breaks after a row: a break follows its row, and goes with it
  for (const list of part.named('rowBreaks')) {
    const breaks = part.childrenOf(list, 'brk');
    let kept = breaks.length;
    for (const brk of breaks) {
      const id = Number(part.attribute(brk, 'id'));
      if (!Number.isInteger(id) || id < 1) continue;
      const moved = /\d+$/.exec(shift(`$A${id}`, name));
      if (!moved) {
        splices.push({ from: brk.start, to: brk.end, text: '' });
        kept--;
      } else if (Number(moved[0]) !== id) splices.push(part.setAttribute(brk, 'id', moved[0]));
    }
    if (kept !== breaks.length) {
      // both counts in one splice of the list's tag
      let text = part.attributeText(list);
      for (const attribute of ['count', 'manualBreakCount'])
        if (part.attribute(list, attribute) !== undefined)
          text = setAttributeText(text, attribute, String(kept));
      splices.push({
        from: list.nameEnd,
        to: list.openEnd - (list.empty ? 2 : 1),
        text,
      });
    }
  }
  // a link to a place in the workbook: a reference, moved as a formula's
  for (const element of part.named('hyperlink')) {
    if (gone.has(element) || inRemoved(element)) continue;
    const location = part.attribute(element, 'location');
    if (location === undefined) continue;
    const shifted = shift(location, name);
    if (shifted !== location) splices.push(part.setAttribute(element, 'location', shifted));
  }
  // a colour scale's, data bar's or icon set's threshold given as a reference or a formula
  // (found by the reference scan, ref-scan.ts: before, it kept pointing at the old row)
  for (const element of part.named('cfvo')) {
    if (inRemoved(element) || gone.has(element)) continue;
    const value = part.attribute(element, 'val');
    if (value === undefined || !/[A-Za-z]/.test(value)) continue;
    const shifted = shift(value, name);
    if (shifted !== value) splices.push(part.setAttribute(element, 'val', shifted));
  }
  for (const elementName of FORMULA_ELEMENTS) {
    for (const element of part.named(elementName)) {
      if (element.empty || inRemoved(element)) continue;
      const text = part.textOf(element);
      if (text === null) return null;
      let rule = element.parent;
      while (rule && rule.parent && part.attribute(rule, 'sqref') === undefined) rule = rule.parent;
      const sqref = rule ? part.attribute(rule, 'sqref') : undefined;
      const shifted = shiftRuleFormula(text, sqref, name, shift);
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

/**
 * A form control's links moved: the cell it sets and the range it lists,
 * stored as formulas relative to the sheet it sits on (`own`), in a control
 * properties part's attributes (fmlaLink="$C$1") or a legacy control's VML
 * elements (<x:FmlaLink>Lists!$B$3</x:FmlaLink>).
 */
export function shiftControlFormulas(xml: string, own: string, shift: ShiftRefs): string {
  const moved = (value: string): string => escapeXml(shift(unescapeXml(value), own));
  return xml
    .replace(
      /\b(fmlaLink|fmlaRange|fmlaGroup|fmlaTxbx)="([^"]*)"/g,
      (_, name: string, value: string) => `${name}="${moved(value)}"`,
    )
    .replace(
      /<(x:Fmla(?:Link|Range|Group|Txbx))>([^<]*)<\/\1>/g,
      (_, tag: string, value: string) => `<${tag}>${moved(value)}</${tag}>`,
    );
}
