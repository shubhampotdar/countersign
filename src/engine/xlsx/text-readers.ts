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
import { argumentsOf, literalEnd } from './unsure-inputs';
import { cellList, positionKey, type CellModel, type Pos, type WorkbookModel } from './types';

/** What a function does with a text in each argument (`converts`). */
type ArgumentRule =
  /** reads every argument as text: tests it, joins it, cuts it, passes it on */
  | 'text'
  /** skips text in a reference, and converts a text given as a value (SUM(TRIM(A1)) is 12 of " 12 ") */
  | 'references'
  /** the arguments, by place from 0, read as text; any other is a number, and converts */
  | ((place: number) => boolean);

const asText =
  (...places: number[]) =>
  (place: number): boolean =>
    places.includes(place);

/**
 * The functions that never make a number of a text, given as Excel gives it
 * to them: in the places shown, a text is looked up, compared, cut, joined,
 * tested or passed on. A text in any other place (INDEX's row, LEFT's
 * count, IF's condition), or given as a value to a function over references,
 * Excel converts. Any function not listed may convert. NOT is not listed:
 * NOT("x") is an error in Excel, and the engine's was not shown alike.
 */
const ARGUMENT_RULES = new Map<string, ArgumentRule>([
  ...[
    'IFERROR',
    'IFNA',
    'SWITCH',
    'CONCATENATE',
    'CONCAT',
    'TRIM',
    'CLEAN',
    'UPPER',
    'LOWER',
    'PROPER',
    'T',
    'EXACT',
    'LEN',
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
    'ROW',
    'COLUMN',
    'ROWS',
    'COLUMNS',
  ].map((name): [string, ArgumentRule] => [name, 'text']),
  ...['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'AND', 'OR', 'XOR'].map(
    (name): [string, ArgumentRule] => [name, 'references'],
  ),
  ['IF', asText(1, 2)],
  ['IFS', (place) => place % 2 === 1],
  ['CHOOSE', (place) => place > 0],
  ['VLOOKUP', asText(0, 1)],
  ['HLOOKUP', asText(0, 1)],
  ['XLOOKUP', asText(0, 1, 2, 3)],
  ['INDEX', asText(0)],
  ['MATCH', asText(0, 1)],
  ['XMATCH', asText(0, 1)],
  ['TEXTJOIN', (place) => place !== 1],
  ['LEFT', asText(0)],
  ['RIGHT', asText(0)],
  ['MID', asText(0)],
  ['FIND', asText(0, 1)],
  ['SEARCH', asText(0, 1)],
  ['SUBSTITUTE', asText(0, 1, 2)],
  ['REPLACE', asText(0, 3)],
  ['REPT', asText(0)],
]);

/** Functions whose value is a number or a logical value, never a text: one fills a number's place. */
const NUMBER_VALUED = new Set([
  'MATCH',
  'XMATCH',
  'ROW',
  'ROWS',
  'COLUMN',
  'COLUMNS',
  'LEN',
  'FIND',
  'SEARCH',
  'COUNT',
  'COUNTA',
  'COUNTBLANK',
  'SUM',
  'AVERAGE',
  'MIN',
  'MAX',
  'AND',
  'OR',
  'XOR',
  'EXACT',
  'ISBLANK',
  'ISTEXT',
  'ISNONTEXT',
  'ISNUMBER',
  'ISERROR',
  'ISERR',
  'ISNA',
  'ISLOGICAL',
]);

/** Text, quoted sheet names and bracketed table parts, taken out before operators are looked for. */
const QUOTED = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]/g;

/** An operator that makes a number of its operands, or a number written with an exponent's sign. */
const ARITHMETIC = /[+\-*/^%]/;

/** A reference alone, to a cell, a range, whole columns or rows, on a sheet named or not. */
const PLAIN_REFERENCE =
  /^\s*(?:(?:'(?:[^']|'')+'|[^!'"\s()]+)!)?(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)\s*$/i;

const NUMBER_LITERAL = /^\s*\d*\.?\d+(?:e\d+)?\s*$/i;
const LOGICAL_LITERAL = /^\s*(?:TRUE|FALSE)(?:\(\))?\s*$/i;
const CALL = /^\s*(?:_xlfn\.)?([A-Za-z][\w.]*)\s*\(/i;

/** Each function call of a formula, nested ones too: its name (upper-cased, no prefix) and its arguments' texts. */
function callsOf(formula: string): Array<{ name: string; args: string[] }> {
  const calls: Array<{ name: string; args: string[] }> = [];
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      i = literalEnd(formula, i);
      continue;
    }
    if (ch !== '(') continue;
    const name = /(?:_xlfn\.)?([A-Za-z][\w.]*)\s*$/i.exec(formula.slice(Math.max(0, i - 64), i));
    if (!name) continue;
    calls.push({ name: name[1].toUpperCase(), args: argumentsOf(formula, i).texts });
  }
  return calls;
}

/** Whether an expression has a comparison outside brackets and text: its value is a logical value. */
function compares(text: string): boolean {
  let depth = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"' || ch === "'") i = literalEnd(text, i);
    else if (ch === '(' || ch === '{') depth++;
    else if (ch === ')' || ch === '}') depth--;
    else if (depth === 0 && (ch === '=' || ch === '<' || ch === '>')) return true;
  }
  return false;
}

/** Whether an argument in a number's place can hold no text: a number, a logical value, a comparison, or a function valued so. */
function noText(text: string): boolean {
  if (!text.trim() || NUMBER_LITERAL.test(text) || LOGICAL_LITERAL.test(text) || compares(text))
    return true;
  const call = CALL.exec(text);
  if (!call || !NUMBER_VALUED.has(call[1].toUpperCase())) return false;
  // the call is the whole argument
  return argumentsOf(text, call[0].length - 1).close === text.trimEnd().length - 1;
}

/**
 * Whether a formula may make a number of a text it reads. Not when it does
 * no arithmetic and each of its calls, nested ones too, takes a text only
 * where it reads it as text: a function over references only references
 * (SUM(A1:A9), not SUM(TRIM(A1))), and a number's place (INDEX's row) only
 * what can hold no text. What cannot be told converts: the formula is marked.
 */
function converts(
  formula: string,
  functions: ReadonlySet<string>,
  names: ReadonlySet<string>,
): boolean {
  if (names.size) return true;
  for (const fn of functions) if (!ARGUMENT_RULES.has(fn)) return true;
  if (ARITHMETIC.test(formula.replace(QUOTED, ''))) return true;
  for (const { name, args } of callsOf(formula)) {
    const rule = ARGUMENT_RULES.get(name);
    if (!rule) return true;
    if (rule === 'text') continue;
    for (const [place, arg] of args.entries()) {
      if (rule === 'references') {
        if (!PLAIN_REFERENCE.test(arg)) return true;
      } else if (!rule(place) && !noText(arg)) return true;
    }
  }
  return false;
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
