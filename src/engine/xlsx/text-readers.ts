/**
 * Which formulas turn a text into a number (E3). Text a locale may read as
 * a date ("03/04/2026"), or a number Excel and HyperFormula read apart (a
 * number beside a no-break space), matters only where a formula makes a
 * number of it: arithmetic, VALUE, a date function. A formula that only
 * looks it up, compares it, joins it or tests it reads it as text in Excel
 * and in the engine alike. Before, every formula reading such a cell (a
 * VLOOKUP over a whole table holding one) was kept marked not recalculated,
 * with all it fed: 2,869 of 2,873 fed formulas in one real workbook.
 *
 * Followed from the texts: a formula that reads one either converts it
 * (then it is marked, as before) or, where its own value is text, may pass
 * it on (then what reads it is followed the same way). A formula whose value
 * is a number, a logical value or an error passes on no text.
 */
import type { Area, FormulaReader } from './reads';
import { cellList, positionKey, type CellModel, type Pos, type WorkbookModel } from './types';

/**
 * Functions that read a text argument as text: they look it up, compare it,
 * cut or join it, or test it, never make a number of it. Functions over
 * references (SUM, COUNT, AVERAGE, MIN, MAX) skip text in a reference, in
 * Excel and HyperFormula alike. Any function not listed may convert.
 */
const READS_AS_TEXT = new Set([
  'IF',
  'IFS',
  'IFERROR',
  'IFNA',
  'AND',
  'OR',
  'NOT',
  'XOR',
  'SWITCH',
  'CHOOSE',
  'VLOOKUP',
  'HLOOKUP',
  'XLOOKUP',
  'INDEX',
  'MATCH',
  'XMATCH',
  'CONCATENATE',
  'CONCAT',
  'TEXTJOIN',
  'LEFT',
  'RIGHT',
  'MID',
  'LEN',
  'FIND',
  'SEARCH',
  'SUBSTITUTE',
  'REPLACE',
  'TRIM',
  'CLEAN',
  'UPPER',
  'LOWER',
  'PROPER',
  'EXACT',
  'REPT',
  'T',
  'ISBLANK',
  'ISTEXT',
  'ISNONTEXT',
  'ISNUMBER',
  'ISERROR',
  'ISERR',
  'ISNA',
  'ISLOGICAL',
  'COUNTA',
  'COUNTBLANK',
  'COUNT',
  'SUM',
  'AVERAGE',
  'MIN',
  'MAX',
  'ROW',
  'COLUMN',
  'ROWS',
  'COLUMNS',
]);

/** Text, quoted sheet names and bracketed table parts, taken out before operators are looked for. */
const QUOTED = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]/g;

/** An operator that makes a number of its operands, or a number written with an exponent's sign. */
const ARITHMETIC = /[+\-*/^%]/;

/** Whether a formula may make a number of a text it reads. */
function converts(
  formula: string,
  functions: ReadonlySet<string>,
  names: ReadonlySet<string>,
): boolean {
  if (names.size) return true;
  for (const fn of functions) if (!READS_AS_TEXT.has(fn)) return true;
  return ARITHMETIC.test(formula.replace(QUOTED, ''));
}

/** Most pairs of a formula and a text looked at before the answer is every reader, as before. */
const MOST_PAIRS = 20_000_000;

const holds = (area: Area, sheet: string, at: Pos): boolean =>
  area.sheet === sheet && at.r >= area.r1 && at.r <= area.r2 && at.c >= area.c1 && at.c <= area.c2;

/**
 * The formulas that may make a number of one of `texts` (cells holding the
 * text, or formulas whose text literal holds it), directly or through
 * formulas passing it on; `candidates` are the formulas that read them at
 * any remove (reads.ts `reach`), and `valueOf` a formula's value as the
 * engine computes it. Undefined when following them would cost too much:
 * then every candidate counts.
 */
export function textConverters(
  model: WorkbookModel,
  texts: readonly Pos[],
  candidates: ReadonlySet<string>,
  reader: FormulaReader,
  valueOf: (sheet: string, cell: CellModel) => unknown,
): Set<string> | undefined {
  const formulas: Array<{
    key: string;
    sheet: string;
    cell: CellModel;
    areas: Area[];
    converts: boolean;
  }> = [];
  const textKeys = new Set(texts.map((pos) => positionKey(pos.sheet, pos.r, pos.c)));
  const out = new Set<string>();
  /** texts as found, by sheet as the reader names them (lower-cased) */
  let holders: Array<Pos & { sheetKey: string }> = [];
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet)) {
      const key = positionKey(sheet.name, cell.r, cell.c);
      if (!candidates.has(key) && !textKeys.has(key)) continue;
      if (!cell.formula) {
        if (textKeys.has(key))
          holders.push({
            sheet: sheet.name,
            sheetKey: sheet.name.toLowerCase(),
            r: cell.r,
            c: cell.c,
          });
        continue;
      }
      const reading = reader.read(sheet.name, cell.formula, cell);
      // an array, or a formula whose reading is not known: may convert
      if (!reading || cell.array || cell.spill) {
        out.add(key);
        continue;
      }
      const converting = converts(cell.formula, reading.functions, reading.names);
      // a formula holding the text itself: converts it, or passes it on as its value
      if (textKeys.has(key)) {
        if (converting) out.add(key);
        else
          holders.push({
            sheet: sheet.name,
            sheetKey: sheet.name.toLowerCase(),
            r: cell.r,
            c: cell.c,
          });
        continue;
      }
      formulas.push({ key, sheet: sheet.name, cell, areas: reading.areas, converts: converting });
    }
  if (formulas.length * Math.max(1, texts.length) > MOST_PAIRS) return undefined;
  let pairs = 0;
  const decided = new Set<string>();
  while (holders.length) {
    const next: typeof holders = [];
    for (const formula of formulas) {
      if (decided.has(formula.key)) continue;
      pairs += holders.length;
      if (pairs > MOST_PAIRS) return undefined;
      const reads = holders.some((at) =>
        formula.areas.some((area) => holds(area, at.sheetKey, at)),
      );
      if (!reads) continue;
      decided.add(formula.key);
      if (formula.converts) {
        out.add(formula.key);
        continue;
      }
      // its value text (Excel's or the engine's): it may pass the text on
      const value = valueOf(formula.sheet, formula.cell);
      if (typeof value === 'string' || typeof formula.cell.value === 'string')
        next.push({
          sheet: formula.sheet,
          sheetKey: formula.sheet.toLowerCase(),
          r: formula.cell.r,
          c: formula.cell.c,
        });
    }
    holders = next;
  }
  return out;
}
