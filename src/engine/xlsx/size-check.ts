/**
 * Counting what a workbook declares before ExcelJS reads it. ExcelJS creates
 * an object for every cell of a merged range, of a data validation range and
 * of a defined name's range, so a single line such as
 * `<mergeCell ref="A1:J1000000"/>` costs it as much memory as ten million
 * typed cells. Those cells count towards the cell limit with the ordinary
 * ones, in the parts ExcelJS reads: the workbook part, and the worksheet parts
 * it recognises by name.
 */
import type { EntryVisitor } from '../common/archive';
import { checkLimit, type Limits } from '../common/limits';
import { countElements } from '../common/xml';
import { lettersToCol } from './a1';

/** ExcelJS reads the workbook at exactly this path, and worksheets whose path matches the pattern. */
export const WORKBOOK_PART = 'xl/workbook.xml';
const WORKSHEET_PART = /xl\/worksheets\/sheet\d+\.xml/;

/** A rectangle such as A1:J1000000 or $A$1:$J$1000000, in a reference list or a formula. */
const RECTANGLE = /\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)/gi;
const MERGE_REF = /<mergeCell\b[^>]*?\bref="([^"]*)"/g;
const VALIDATION_SQREF = /<dataValidation\b[^>]*?\bsqref="([^"]*)"/g;
const DEFINED_NAME_TEXT = /<definedName\b[^>]*>([^<]*)<\/definedName>/g;

/** The cells of every rectangle in a text. Whole rows and columns are not expanded by ExcelJS, and not counted. */
function rectangleCells(text: string): number {
  let cells = 0;
  for (const match of text.matchAll(RECTANGLE)) {
    const rows = Math.abs(Number(match[4]) - Number(match[2])) + 1;
    const cols = Math.abs(lettersToCol(match[3]) - lettersToCol(match[1])) + 1;
    cells += rows * cols;
  }
  return cells;
}

/** The rectangles named by one attribute or element in every match of `pattern`. */
function capturedCells(xml: string, pattern: RegExp): number {
  let cells = 0;
  for (const match of xml.matchAll(pattern)) cells += rectangleCells(match[1]);
  return cells;
}

function worksheetCells(xml: string): number {
  return (
    countElements(xml, 'c') + capturedCells(xml, MERGE_REF) + capturedCells(xml, VALIDATION_SQREF)
  );
}

/** A visitor for `checkArchive` that enforces the sheet and cell limits. */
export function workbookSizeCheck(limits: Limits): EntryVisitor {
  let cells = 0;
  return (name, content) => {
    const isWorkbook = name === WORKBOOK_PART;
    if (!isWorkbook && !WORKSHEET_PART.test(name)) return;
    // the markup counted is ASCII, which this decoding keeps whatever the text around it
    const xml = content.toString('latin1');
    if (isWorkbook) {
      checkLimit(limits, 'sheets', countElements(xml, 'sheet'));
      cells += capturedCells(xml, DEFINED_NAME_TEXT);
    } else cells += worksheetCells(xml);
    checkLimit(limits, 'cells', cells);
  };
}
