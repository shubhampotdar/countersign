/**
 * 3-D references (Jan:Mar!A1, 'Jan:Mar 24'!A1) as the engine is given them
 * (the tenth review, must 3). HyperFormula has no 3-D reference: it reads the
 * unquoted form as a malformed range and the quoted one as a sheet named
 * "Jan:Mar 24" that does not exist, #REF!, which was then taken as Excel's
 * error. A formula holding one is never given to it as it stands.
 *
 * Where a 3-D reference is a whole argument of a function that takes a list
 * of references and reads them as one (SUM, COUNT, AVERAGE, MAX…), it is
 * written out as the same reference on each sheet from the first to the
 * last, in the workbook's order: SUM(Jan:Mar!A1) is SUM(Jan!A1,Feb!A1,Mar!A1)
 * exactly, a sheet inserted between them included. Anywhere else (an
 * operator, another function, a name), the formula is `unclear`, to be
 * marked rather than computed.
 */
import { quoteSheetName } from './a1';
import { parseRefAt } from './formula';
import { sheetPrefixAt } from './reads';
import { functionCalls } from './stored-form';
import { positionKey, type SheetModel, type WorkbookModel } from './types';

/**
 * The functions that read a list of references as one list, so a 3-D
 * reference among their arguments is the same as each of its sheets' in
 * turn (Excel's help lists the functions taking 3-D references; these are
 * those whose result does not hang on where in the list an argument is).
 */
const LIST_FUNCTIONS = new Set(
  `SUM AVERAGE AVERAGEA COUNT COUNTA MAX MAXA MIN MINA PRODUCT STDEV STDEVA STDEVP STDEVPA
  STDEV.S STDEV.P VAR VARA VARP VARPA VAR.S VAR.P`.split(/\s+/),
);

/** A 3-D reference found in a formula: where it is, and the sheets it names first and last. */
interface Found {
  start: number;
  end: number;
  first: string;
  last: string;
  /** the reference after the prefix */
  ref: string;
}

/** Each 3-D reference of a formula, outside strings: the one recognition of the prefix (reads.ts). */
export function threeDReferences(formula: string): Found[] {
  const out: Found[] = [];
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"') {
      for (i++; i < formula.length; i++)
        if (formula[i] === '"') {
          if (formula[i + 1] !== '"') break;
          i++;
        }
      continue;
    }
    const prefix = sheetPrefixAt(formula, i);
    if (!prefix) {
      // a quoted name that is no prefix: past its closing quote
      if (ch === "'")
        for (i++; i < formula.length; i++)
          if (formula[i] === "'") {
            if (formula[i + 1] !== "'") break;
            i++;
          }
      continue;
    }
    const ref = parseRefAt(formula, prefix.end);
    if (prefix.last !== undefined) {
      const end = ref ? ref.end : prefix.end;
      out.push({
        start: i,
        end,
        first: prefix.first,
        last: prefix.last,
        ref: formula.slice(prefix.end, end),
      });
    }
    i = (ref ? ref.end : prefix.end) - 1;
  }
  return out;
}

/** Where a call's arguments are: each one's span, and the closing bracket. */
function argumentSpans(formula: string, open: number): Array<{ start: number; end: number }> {
  const spans: Array<{ start: number; end: number }> = [];
  let depth = 0;
  let from = open + 1;
  for (let i = open + 1; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      for (i++; i < formula.length; i++)
        if (formula[i] === ch) {
          if (formula[i + 1] !== ch) break;
          i++;
        }
    } else if (ch === '(' || ch === '{') depth++;
    else if ((ch === ')' || ch === '}') && depth > 0) depth--;
    else if (ch === ')') {
      spans.push({ start: from, end: i });
      return spans;
    } else if (ch === ',' && depth === 0) {
      spans.push({ start: from, end: i });
      from = i + 1;
    }
  }
  return spans;
}

/**
 * The formula with each 3-D reference that is a whole argument of a list
 * function written out over its sheets; undefined when one is anywhere
 * else, or names a sheet the workbook does not have.
 */
export function expandedThreeD(formula: string, sheetOrder: string[]): string | undefined {
  const found = threeDReferences(formula);
  if (!found.length) return formula;
  const lower = sheetOrder.map((name) => name.toLowerCase());
  // each list function's whole arguments, by where they start
  const whole = new Map<number, number>();
  for (const call of functionCalls(formula))
    if (LIST_FUNCTIONS.has(call.name))
      for (const span of argumentSpans(formula, call.end)) {
        const lead = formula.slice(span.start, span.end).search(/\S/);
        const trail = formula.slice(span.start, span.end).trimEnd().length;
        if (lead >= 0) whole.set(span.start + lead, span.start + trail);
      }
  let out = formula;
  for (const one of found.toReversed()) {
    if (!one.ref || whole.get(one.start) !== one.end) return undefined;
    const from = lower.indexOf(one.first.toLowerCase());
    const to = lower.indexOf(one.last.toLowerCase());
    if (from < 0 || to < 0) return undefined;
    const sheets = sheetOrder.slice(Math.min(from, to), Math.max(from, to) + 1);
    const text = sheets.map((name) => `${quoteSheetName(name)}!${one.ref}`).join(',');
    out = out.slice(0, one.start) + text + out.slice(one.end);
  }
  return out;
}

/**
 * The model as the engine is to compute it: each 3-D reference written out
 * where that is exact; and the formulas where it is not, by `positionKey`,
 * to be marked. The model itself when it has none.
 */
export function expandingThreeD(model: WorkbookModel): {
  model: WorkbookModel;
  unclear: Set<string>;
} {
  const unclear = new Set<string>();
  const order = model.sheets.map((sheet) => sheet.name);
  let changed = false;
  const sheets = model.sheets.map((sheet): SheetModel => {
    let cells: SheetModel['cells'] | undefined;
    for (const key in sheet.cells) {
      const cell = sheet.cells[key];
      if (!cell.formula || !cell.formula.includes('!') || !cell.formula.includes(':')) continue;
      const formula = expandedThreeD(cell.formula, order);
      if (formula === cell.formula) continue;
      if (formula === undefined) {
        unclear.add(positionKey(sheet.name, cell.r, cell.c));
        continue;
      }
      cells ??= { ...sheet.cells };
      cells[key] = { ...cell, formula };
    }
    if (!cells) return sheet;
    changed = true;
    return { ...sheet, cells };
  });
  return { model: changed ? { ...model, sheets } : model, unclear };
}
