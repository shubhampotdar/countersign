/**
 * A formula as a person writes it and as a file stores it: the one pair of
 * functions every writer and every reader of a formula's text goes through
 * (the tenth review, must 1). Excel stores a function newer than Excel 2007
 * with a prefix (`_xlfn.IFS`, `_xlfn._xlws.FILTER`) and reads one stored
 * without it as a name it does not know: #NAME?. The table of which
 * functions take which prefix is excel-functions.ts's; no other code adds or
 * removes one.
 *
 * - `storedFormula`: each function call given the prefix the table gives it,
 *   any prefix already there replaced; the rest left as written.
 * - `displayFormula`: every function's prefix removed, as Excel shows the
 *   formula; what HyperFormula is given, and what a person reads.
 *
 * For a formula Excel saved, `storedFormula(displayFormula(f))` is `f`
 * (stored-form.test.ts holds every formula of the real files to it).
 */
import { storedPrefix } from './excel-functions';

/** A function's prefix as a file stores it: one or more of _xlfn. and _xlws. */
const PREFIX = /^(?:_(?:xlfn|xlws)\.)+/i;
/** A name: letters of any script, digits, _ . ? and \ (not first: a digit, . or ?). */
const NAME = /[\p{L}_\\][\p{L}\p{N}_.?\\]*/uy;
/** What may come just before a name: anything that cannot be a name's own character. */
const NAME_CHARACTER = /[\p{L}\p{N}_.?\\$]/u;

/** The end of the literal (a string's, a quoted sheet name's) starting at `i`: the index of its closing quote. */
function literalEnd(text: string, i: number): number {
  const quote = text[i];
  let j = i + 1;
  while (j < text.length) {
    if (text[j] === quote) {
      if (text[j + 1] === quote) {
        j += 2;
        continue;
      }
      return j;
    }
    j++;
  }
  return text.length - 1;
}

/** The end of a bracketed part (a table's columns, a linked workbook) starting at `i`: past its last `]`. */
function bracketEnd(text: string, i: number): number {
  let depth = 0;
  for (let j = i; j < text.length; j++) {
    const ch = text[j];
    // an apostrophe in a table's column escapes the next character
    if (ch === "'") {
      j++;
      continue;
    }
    if (ch === '[') depth++;
    else if (ch === ']' && --depth === 0) return j + 1;
  }
  return text.length;
}

/**
 * Each function `formula` calls, outside its strings, quoted sheet names and
 * brackets: where its name starts and ends (prefix included) and the name as
 * a formula calls it, upper-cased and without a prefix.
 */
export function functionCalls(
  formula: string,
): Array<{ start: number; end: number; name: string }> {
  const out: Array<{ start: number; end: number; name: string }> = [];
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      i = literalEnd(formula, i) + 1;
      continue;
    }
    if (ch === '[') {
      i = bracketEnd(formula, i);
      continue;
    }
    NAME.lastIndex = i;
    const match = !NAME_CHARACTER.test(formula[i - 1] ?? '') && NAME.exec(formula);
    if (!match) {
      i++;
      continue;
    }
    const end = i + match[0].length;
    if (formula[end] === '(')
      out.push({ start: i, end, name: match[0].replace(PREFIX, '').toUpperCase() });
    i = end;
  }
  return out;
}

/** `formula` with each function call's name replaced by `rename(name as written, name as called)`. */
function renamed(formula: string, rename: (written: string, name: string) => string): string {
  let out = '';
  let from = 0;
  for (const call of functionCalls(formula)) {
    out += formula.slice(from, call.start) + rename(formula.slice(call.start, call.end), call.name);
    from = call.end;
  }
  return out + formula.slice(from);
}

/** The formula as a file stores it: each function with the prefix the table gives it. */
export function storedFormula(display: string): string {
  return renamed(display, (written, name) => {
    const prefix = storedPrefix(name);
    const bare = written.replace(PREFIX, '');
    // a prefix only where the table gives one, before the name upper-cased as Excel stores it;
    // the name otherwise as written
    return prefix ? prefix + name : bare;
  });
}

/** The formula as Excel shows it: no function's prefix. */
export function displayFormula(stored: string): string {
  if (!stored.includes('_xl') && !stored.includes('_XL')) return stored;
  return renamed(stored, (written) => written.replace(PREFIX, ''));
}

/** The functions `formula` calls without the prefix a file stores them with (or with another), each once. */
export function misstoredFunctions(formula: string): string[] {
  const out = new Set<string>();
  for (const call of functionCalls(formula)) {
    const written = PREFIX.exec(formula.slice(call.start, call.end))?.[0] ?? '';
    if (written.toLowerCase() !== storedPrefix(call.name).toLowerCase()) out.add(call.name);
  }
  return [...out];
}
