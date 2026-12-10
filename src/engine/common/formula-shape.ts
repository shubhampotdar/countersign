/**
 * Whether a formula is whole, judged by its shape alone, knowing no function
 * (the ninth review: `=SUM(`, `=+` and `==1` were written as formulas, and
 * Excel refuses to open such a cell's formula). A formula is whole when:
 *
 * - it holds something;
 * - every quote is closed: a string's ("" inside is one quote), a sheet
 *   name's ('' inside is one);
 * - every bracket is closed in order, and closes one: ( ) of a group or a
 *   function's arguments, { } of an array, [ ] of a table's column or a
 *   linked workbook (an apostrophe inside escapes the next character);
 * - every operator has what it applies to: a binary one (* / ^ & = < > <= >=
 *   <> :) something on each side, a sign (+ - @) something after it, a
 *   percent sign something before it;
 * - a group's brackets hold something, and a function's arguments may be
 *   empty (IF(A1,,1));
 * - a semicolon is only between an array's rows.
 *
 * What a name, a reference or a function means is not judged: an unknown
 * function is Excel's #NAME?, not a damaged file. Spaces between two things
 * are Excel's intersection, and allowed.
 */

/** The characters that end a name, a number or a reference. */
const PUNCTUATION = new Set('+-*/^&=<>:,;%(){}[]"\'@ \t\r\n');

/** Binary operators, longest first. */
const BINARY = ['<=', '>=', '<>', '*', '/', '^', '&', '=', '<', '>', ':'];

type Context = 'call' | 'group' | 'array';

/** Why a formula (written without its leading "=") is not whole, or null when it is. */
export function formulaProblem(formula: string): string | null {
  const stack: Context[] = [];
  /** true where the next token must be an operand (at the start, after an operator) */
  let expecting = true;
  /** the last token: what an error names */
  let last = '';
  /** whether the last token was a name, with nothing between it and here */
  let afterName = false;
  /** an argument may be empty: right after a function's "(" or a "," between its arguments */
  let emptyArgument = false;
  let seen = false;
  const operand = (): void => {
    expecting = false;
    emptyArgument = false;
    seen = true;
  };
  const binary = (op: string): string | null => {
    if (expecting) return `${describe(op)} has nothing before it`;
    expecting = true;
    emptyArgument = false;
    last = op;
    return null;
  };
  for (let i = 0; i < formula.length;) {
    const ch = formula[i];
    if (/\s/.test(ch)) {
      afterName = false;
      i++;
      continue;
    }
    if (ch === '"' || ch === "'") {
      const end = quoteEnd(formula, i);
      if (end < 0)
        return ch === '"'
          ? 'a string’s quote " is opened and not closed'
          : "a sheet name’s quote ' is opened and not closed";
      operand();
      afterName = ch === "'";
      last = formula.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    if (ch === '[') {
      const end = bracketEnd(formula, i);
      if (end < 0) return 'a bracket [ is opened and not closed';
      operand();
      afterName = true;
      last = formula.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    if (ch === ']') return 'a bracket ] closes none opened';
    if (ch === '(') {
      // a function's arguments after a name; else a group (after something, an intersection)
      const call = afterName && !expecting;
      stack.push(call ? 'call' : 'group');
      expecting = true;
      emptyArgument = call;
      afterName = false;
      last = '(';
      i++;
      continue;
    }
    if (ch === ')' || ch === '}') {
      const open = stack.pop();
      if (ch === ')' && open !== 'call' && open !== 'group')
        return open === 'array'
          ? 'a bracket ) closes an array’s { instead of a ('
          : 'a bracket ) closes none opened';
      if (ch === '}' && open !== 'array')
        return open
          ? `a bracket } closes a ( instead of an array’s {`
          : 'a bracket } closes none opened';
      if (expecting && !(open === 'call' && emptyArgument))
        return last === '(' || last === '{'
          ? `the brackets ${last}${ch} hold nothing`
          : `${describe(last)} has nothing after it`;
      operand();
      afterName = false;
      last = ch;
      i++;
      continue;
    }
    if (ch === '{') {
      stack.push('array');
      expecting = true;
      emptyArgument = false;
      afterName = false;
      last = '{';
      i++;
      continue;
    }
    if (ch === ',') {
      const where = stack.at(-1);
      afterName = false;
      if (where === 'call') {
        if (expecting && !emptyArgument) return `${describe(last)} has nothing after it`;
        expecting = true;
        emptyArgument = true;
        last = ',';
        i++;
        continue;
      }
      const problem = binary(',');
      if (problem) return problem;
      i++;
      continue;
    }
    if (ch === ';') {
      if (stack.at(-1) !== 'array')
        return 'a semicolon is only between an array’s rows: Excel separates arguments with commas';
      afterName = false;
      const problem = binary(';');
      if (problem) return problem;
      i++;
      continue;
    }
    if (ch === '+' || ch === '-' || ch === '@') {
      afterName = false;
      if (!expecting) {
        if (ch === '@') return 'an @ stands only before what it applies to';
        expecting = true;
      }
      emptyArgument = false;
      last = ch;
      i++;
      continue;
    }
    if (ch === '%') {
      if (expecting) return `${describe('%')} has nothing before it`;
      afterName = false;
      last = '%';
      i++;
      continue;
    }
    const op = BINARY.find((candidate) => formula.startsWith(candidate, i));
    if (op) {
      afterName = false;
      const problem = binary(op);
      if (problem) return problem;
      i += op.length;
      continue;
    }
    // a name, a number, a reference or an error: up to the next punctuation
    let end = i;
    while (end < formula.length && !PUNCTUATION.has(formula[end])) end++;
    operand();
    afterName = true;
    last = formula.slice(i, end);
    i = end;
  }
  if (!seen && !stack.length && !last) return 'it holds nothing after the =';
  const open = stack.at(-1);
  if (open) return `a bracket ${open === 'array' ? '{' : '('} is opened and not closed`;
  if (expecting) return `${describe(last)} has nothing after it`;
  return null;
}

/** An operator or a bracket as a refusal names it. */
function describe(token: string): string {
  if (token === '%') return 'the percent sign %';
  if (token === ',') return 'the comma';
  if (token === ';') return 'the semicolon';
  if (token === '(' || token === '{') return `the bracket ${token}`;
  return `the operator ${token}`;
}

/** The index of the quote closing the one at `start` (a doubled quote is one inside), or -1. */
function quoteEnd(text: string, start: number): number {
  const quote = text[start];
  for (let i = start + 1; i < text.length; i++) {
    if (text[i] !== quote) continue;
    if (text[i + 1] === quote) {
      i++;
      continue;
    }
    return i;
  }
  return -1;
}

/** The index of the ] closing the [ at `start`, brackets nested, an apostrophe escaping; or -1. */
function bracketEnd(text: string, start: number): number {
  let depth = 0;
  for (let i = start; i < text.length; i++) {
    const ch = text[i];
    if (ch === "'") {
      i++;
      continue;
    }
    if (ch === '[') depth++;
    else if (ch === ']' && --depth === 0) return i;
  }
  return -1;
}
