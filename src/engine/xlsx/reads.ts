/**
 * What a formula reads: the one answer every part of the engine asks for
 * (what a change feeds, what a visibility change feeds, what a mark spreads
 * to, whether a formula is volatile, what calibration may judge).
 *
 * The answer is total. It is the full set of cells the formula can read, or
 * null, "unknown", and it is a set only when every token of the formula was
 * recognised and accounted for: a reference (plain, absolute, whole rows or
 * columns, on another sheet, 3-D across sheets), a defined name that resolves
 * (in turn), a structured reference resolved to its table's columns, a
 * function Excel has, an operator, a literal. Anything else, text this does
 * not follow included, is unknown, and unknown is fed by any change, as
 * INDIRECT is. A range built at run time (B1:INDEX(B:B,n), INDEX():INDEX())
 * reads the bounding range of its pieces; an intersection or a union reads
 * all its operands. A function reads as excel-functions.ts says, a range it
 * stretches included (SUMIF(A1:A3,">0",B1) reads B1:B3).
 */
import { MAX_COL, MAX_ROW } from './a1';
import {
  ORDER_FREE_FUNCTIONS,
  readsOf,
  VOLATILE_FUNCTIONS,
  type ReadingKind,
} from './excel-functions';
import { parseRefAt, readQuotedName, skipBrackets, skipString, type ParsedRef } from './formula';
import {
  positionKey,
  type DefinedNameModel,
  type Pos,
  type TableRange,
  type WorkbookModel,
  cellList,
} from './types';

/** Cells a formula reads, on one sheet (lower-cased). */
export interface Area {
  sheet: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** What a formula reads, when that can be told. */
export interface Reading {
  areas: Area[];
  /** the functions it calls, itself and through the names it uses: upper-cased, without a prefix */
  functions: ReadonlySet<string>;
  /** the defined names it uses, itself and through other names: lower-cased */
  names: ReadonlySet<string>;
  /**
   * only references, literals, operators and functions: no name, table, range
   * built at run time, intersection, union, 3-D reference or spill. A
   * dependency graph that parsed the formula and knows its functions sees all
   * of what it reads.
   */
  simple: boolean;
  /**
   * a range given straight to a function neither shown order-free
   * (ORDER_FREE_FUNCTIONS) nor declared to read by position (excel-functions.ts):
   * its result may move with the order of the range's lines, so it reads by
   * position, and an empty cell in the range may count where it stands
   * (recalc.ts `blankByPosition`)
   */
  byPosition?: true;
}

const ERROR_LITERAL =
  /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!)/iy;
const NUMBER = /\d*\.?\d+(?:[eE][+-]?\d+)?/y;
/** A name as Excel allows it: letters of any script, digits, _ . ? and \ (not first: a digit, . or ?). */
const IDENTIFIER = /[\p{L}_\\][\p{L}\p{N}_.?\\]*/uy;
/** An unquoted sheet name before `!`, or two of them around `:` (a 3-D reference). */
const SHEET_PREFIX = /([\p{L}_\\][\p{L}\p{N}_.\\]*)(?::([\p{L}_\\][\p{L}\p{N}_.\\]*))?!/uy;
const WHITESPACE = /[ \t\r\n]/;
const PREFIX = /^(?:_(?:xlfn|xlws)\.)+/i;

/**
 * The sheet prefix starting at `i`, quoted or not: the sheet's name, or the
 * first and last of a 3-D reference ('Jan:Mar 24'!, Jan:Feb!), and where the
 * reference after it starts. undefined where none starts there; null for a
 * quoted name that is not a sheet prefix Excel writes (an external
 * workbook's [1], or no `!` after it). The one recognition of a sheet prefix,
 * for the reader and for what gives formulas to the engine (three-d.ts).
 */
export function sheetPrefixAt(
  formula: string,
  i: number,
): { first: string; last?: string; end: number } | null | undefined {
  if (formula[i] === "'") {
    const { name, close } = readQuotedName(formula, i);
    if (formula[close] !== "'" || formula[close + 1] !== '!') return null;
    if (name.includes('[') || name.includes(']')) return null;
    const colon = name.indexOf(':');
    return colon < 0
      ? { first: name, end: close + 2 }
      : { first: name.slice(0, colon), last: name.slice(colon + 1), end: close + 2 };
  }
  if (isNameChar(formula[i - 1]) || formula[i - 1] === "'") return undefined;
  const prefix = sticky(SHEET_PREFIX, formula, i);
  // a cell such as A1 is never a sheet's name here: A1!B2 is not a formula Excel writes
  if (!prefix) return undefined;
  return prefix[2]
    ? { first: prefix[1], last: prefix[2], end: i + prefix[0].length }
    : { first: prefix[1], end: i + prefix[0].length };
}

/** An external workbook's number, as a formula stores it: [1]. */
const EXTERNAL_BOOK = /\[\d+\]/y;
const EXTERNAL_SHEET = /[\p{L}\p{N}_.]*/uy;

/**
 * Where a reference to another workbook that starts at `i` ends (its book,
 * its sheet if any, and the cell, range or name after `!`); undefined when
 * none starts there, null when one does but cannot be read to its end.
 */
export function externalRefEnd(formula: string, i: number): number | null | undefined {
  let after: number;
  if (formula[i] === "'") {
    const { name, close } = readQuotedName(formula, i);
    if (!/^\[\d+\]/.test(name)) return undefined;
    if (formula[close] !== "'" || formula[close + 1] !== '!') return null;
    after = close + 2;
  } else {
    const book = sticky(EXTERNAL_BOOK, formula, i);
    if (!book) return undefined;
    const sheet = sticky(EXTERNAL_SHEET, formula, i + book[0].length);
    const bang = i + book[0].length + (sheet?.[0].length ?? 0);
    if (formula[bang] !== '!') return null;
    after = bang + 1;
  }
  const ref = parseRefAt(formula, after);
  if (ref) return ref.end;
  const word = sticky(IDENTIFIER, formula, after);
  return word ? after + word[0].length : null;
}

/** For a function that stretches a range: the argument stretched, and the one whose shape it takes. */
const STRETCHES: Record<string, { stretched: number; shape: number }> = {
  SUMIF: { stretched: 2, shape: 0 },
  AVERAGEIF: { stretched: 2, shape: 0 },
  LOOKUP: { stretched: 2, shape: 1 },
};

/**
 * The range Excel reads for `written` when it takes the shape of `shape`:
 * from its top-left cell, as tall and wide as `shape` (SUMIF's sum range);
 * for LOOKUP's result vector, as long as the lookup vector along its own
 * line (a single cell along the lookup vector's).
 */
export function stretchedArea(name: string, written: Area, shape: Area): Area {
  const height = shape.r2 - shape.r1 + 1;
  const width = shape.c2 - shape.c1 + 1;
  let rows = height;
  let cols = width;
  if (name === 'LOOKUP') {
    const length = Math.max(height, width);
    const down = written.r2 > written.r1 || (written.c2 === written.c1 && height >= width);
    [rows, cols] = down ? [length, 1] : [1, length];
  }
  return {
    sheet: written.sheet,
    r1: written.r1,
    c1: written.c1,
    r2: Math.min(MAX_ROW, written.r1 + rows - 1),
    c2: Math.min(MAX_COL, written.c1 + cols - 1),
  };
}

/** Whether a reference is absolute in every part: a name's relative one depends on the cell using it. */
function absolute(ref: ParsedRef): boolean {
  switch (ref.kind) {
    case 'cell':
      return ref.absR1 && ref.absC1;
    case 'range':
      return ref.absR1 && ref.absC1 && ref.absR2 && ref.absC2;
    case 'cols':
      return ref.absC1 && ref.absC2;
    case 'rows':
      return ref.absR1 && ref.absR2;
  }
}

function sticky(re: RegExp, text: string, at: number): RegExpExecArray | null {
  re.lastIndex = at;
  return re.exec(text);
}

const isNameChar = (ch: string | undefined): boolean => !!ch && /[\p{L}\p{N}_.?\\$]/u.test(ch);

/** Whether a token starting with `ch` is an operand (for telling an intersection's space from spacing). */
const startsOperand = (ch: string | undefined): boolean =>
  !!ch && (/[\p{L}\p{N}_\\$'"([{#.]/u.test(ch) || ch === '@');

/** The operators a range beside which stands for one value. */
const OPERATOR_BEFORE = '+-*/^&=<>@';
const OPERATOR_AFTER = '+-*/^&=<>%';

/**
 * Whether a range written from `start` to `end` stands where one value is
 * expected, so Excel reads it by the formula's own row or column (implicit
 * intersection, @): outside any function's arguments, or beside an operator
 * (`T!$A$1:$A$10*1`, `IF(A1:A10>5,…)`, `@A1:A10`). An operator inside a
 * function that takes arrays (`SUMPRODUCT((A1:A3>1)*B1:B3)`) is counted
 * too: reading by position only makes a moved formula fed, recalculated and
 * calibrated, never wrong.
 */
function oneValueExpected(
  formula: string,
  start: number,
  end: number,
  stack: ReadonlyArray<{ name: string } | 'group'>,
): boolean {
  let before = start - 1;
  while (before >= 0 && WHITESPACE.test(formula[before])) before--;
  let after = end;
  while (after < formula.length && WHITESPACE.test(formula[after])) after++;
  return (
    stack.every((open) => open === 'group') ||
    (before >= 0 && OPERATOR_BEFORE.includes(formula[before])) ||
    (after < formula.length && OPERATOR_AFTER.includes(formula[after]))
  );
}

/**
 * The table's rows and columns a structured reference's brackets name, or
 * null when they cannot be read; `exact` when they are that rectangle and
 * no more (one run of columns, one run of rows, the row of #This Row in the
 * data), not only its bounds.
 */
function tableAreas(
  table: TableRange,
  spec: string,
  at: { r: number; c: number } | undefined,
): (Area & { exact: boolean }) | null {
  let exact = true;
  const header = table.headerRows ?? 1;
  const totals = table.totalsRows ?? 0;
  const dataR1 = table.r1 + header;
  const dataR2 = table.r2 - totals;
  const rows: Array<[number, number]> = [];
  const cols: number[] = [];
  const column = (raw: string): boolean => {
    const name = raw.replace(/'(.)/g, '$1').trim().toLowerCase();
    if (!table.columns) {
      exact = false;
      return true;
    }
    const index = table.columns.findIndex((candidate) => candidate.toLowerCase() === name);
    if (index < 0) return false;
    cols.push(table.c1 + index);
    return true;
  };
  const special = (item: string): boolean => {
    switch (item.trim().toLowerCase()) {
      case '#all':
        rows.push([table.r1, table.r2]);
        return true;
      case '#data':
        rows.push([dataR1, dataR2]);
        return true;
      case '#headers':
        if (header) rows.push([table.r1, table.r1]);
        else exact = false;
        return true;
      case '#totals':
        if (totals) rows.push([table.r2, table.r2]);
        else exact = false;
        return true;
      case '#this row':
      case '@':
        if (at && at.r >= dataR1 && at.r <= dataR2) rows.push([at.r, at.r]);
        else {
          // outside the data rows Excel reads one row by the formula's place, or none
          rows.push([dataR1, dataR2]);
          exact = false;
        }
        return true;
      default:
        return false;
    }
  };
  let inner = spec.slice(1, -1);
  if (inner.startsWith('@')) {
    special('@');
    inner = inner.slice(1).trim();
    if (inner && !inner.startsWith('[') && !column(inner)) return null;
    if (!inner.startsWith('[')) inner = '';
  }
  if (inner && !inner.startsWith('[')) {
    if (inner.startsWith('#')) {
      if (!special(inner)) return null;
    } else if (!column(inner)) return null;
    inner = '';
  }
  // a list of bracketed items, `,` between them, `:` between two columns
  let i = 0;
  let rangeFrom: number | undefined;
  while (i < inner.length) {
    const ch = inner[i];
    if (WHITESPACE.test(ch) || ch === ',') {
      i++;
      continue;
    }
    if (ch === ':') {
      rangeFrom = cols.at(-1);
      i++;
      continue;
    }
    if (ch !== '[') return null;
    const end = skipBrackets(inner, i);
    const item = inner.slice(i + 1, end - 1);
    i = end;
    if (item.startsWith('#') || item === '@') {
      if (!special(item)) return null;
      continue;
    }
    if (!column(item)) return null;
    if (rangeFrom !== undefined) {
      const to = cols.pop() ?? rangeFrom;
      for (let c = Math.min(rangeFrom, to); c <= Math.max(rangeFrom, to); c++) cols.push(c);
      rangeFrom = undefined;
    }
  }
  if (!rows.length) rows.push([dataR1, dataR2]);
  const r1 = Math.min(...rows.map(([from]) => from));
  const r2 = Math.max(...rows.map(([, to]) => to));
  const c1 = cols.length ? Math.min(...cols) : table.c1;
  const c2 = cols.length ? Math.max(...cols) : table.c2;
  // the columns named one run, and the rows: [[A],[C]] is two areas, not A:C
  if (cols.length && new Set(cols).size !== c2 - c1 + 1) exact = false;
  let covered = r1 - 1;
  for (const [from, to] of rows.toSorted((x, y) => x[0] - y[0])) {
    if (from > covered + 1) exact = false;
    covered = Math.max(covered, to);
  }
  if (r2 < r1)
    return { sheet: table.sheet.toLowerCase(), r1: table.r1, c1, r2: table.r1, c2, exact: false };
  return { sheet: table.sheet.toLowerCase(), r1, c1, r2, c2, exact };
}

/** An area without what was said of it. */
const plain = (area: Area): Area => ({
  sheet: area.sheet,
  r1: area.r1,
  c1: area.c1,
  r2: area.r2,
  c2: area.c2,
});

/**
 * The area a table's structured reference (`Sales[Amt]`, its brackets as
 * `spec`) reads from the cell `at`, when it is one rectangle exactly;
 * null otherwise (two columns apart, #This Row outside the data, a column
 * the table does not have).
 */
export function exactTableArea(
  table: TableRange,
  spec: string,
  at: { r: number; c: number },
): Area | null {
  const area = tableAreas(table, spec, at);
  return area?.exact ? plain(area) : null;
}

/** The bounding range of the areas on each sheet. */
function bounding(areas: Area[]): Area[] {
  const out = new Map<string, Area>();
  for (const area of areas) {
    const was = out.get(area.sheet);
    out.set(
      area.sheet,
      was
        ? {
            sheet: area.sheet,
            r1: Math.min(was.r1, area.r1),
            c1: Math.min(was.c1, area.c1),
            r2: Math.max(was.r2, area.r2),
            c2: Math.max(was.c2, area.c2),
          }
        : area,
    );
  }
  return [...out.values()];
}

/**
 * Reads the formulas of one workbook. Names and tables are looked up in the
 * model given; what each name reads is worked out once.
 */
export class FormulaReader {
  private readonly names = new Map<string, DefinedNameModel[]>();
  private readonly tables = new Map<string, TableRange>();
  private readonly sheetOrder: string[];
  private readonly sheetsKnown: Set<string>;
  /** Each array formula's spill range by `positionKey`, found when a formula first reads one (`A1#`). */
  private spillsFound?: Map<string, Area>;
  private readonly nameReadings = new Map<string, Reading | null>();

  constructor(private readonly model: WorkbookModel) {
    for (const name of model.names ?? []) {
      if (name.name.startsWith('_xlnm.')) continue;
      const key = name.name.toLowerCase();
      const same = this.names.get(key);
      if (same) same.push(name);
      else this.names.set(key, [name]);
    }
    for (const table of model.tables ?? []) this.tables.set(table.name.toLowerCase(), table);
    this.sheetOrder = model.sheets.map((sheet) => sheet.name.toLowerCase());
    this.sheetsKnown = new Set(this.sheetOrder);
  }

  /**
   * The spill ranges, found on first use: a reader is made for every formula
   * pass, and walking every cell of a workbook at the merge budget for them
   * each time cost half a second in one merge (bar case merge-budget-rebuild),
   * where few formulas read a spill.
   */
  private get spills(): Map<string, Area> {
    if (this.spillsFound) return this.spillsFound;
    const found = new Map<string, Area>();
    for (const sheet of this.model.sheets)
      for (const cell of cellList(sheet)) {
        if (!cell.spill) continue;
        const text = cell.spill.replace(/\$/g, '');
        const ref = parseRefAt(text, 0);
        if (ref && ref.end === text.length)
          found.set(positionKey(sheet.name, cell.r, cell.c), {
            sheet: sheet.name.toLowerCase(),
            r1: ref.r1,
            c1: ref.c1,
            r2: ref.r2,
            c2: ref.c2,
          });
      }
    this.spillsFound = found;
    return found;
  }

  /** What the formula in `sheet` (at `at`, for a table's own row) reads, or null when that cannot be told. */
  read(sheet: string, formula: string, at?: { r: number; c: number }): Reading | null {
    return this.readWith(sheet, formula, at, new Set());
  }

  /** What a defined name reads, seen from `sheet` (a name of that sheet's own first). */
  private name(word: string, sheet: string, using: ReadonlySet<string>): Reading | null {
    const key = word.toLowerCase();
    const definitions = this.names.get(key);
    if (!definitions) return null;
    const own = definitions.find((definition) => definition.scope?.toLowerCase() === sheet);
    const definition = own ?? definitions.find((candidate) => candidate.scope === undefined);
    if (!definition) return null;
    const scopeKey = `${definition.scope?.toLowerCase() ?? ''}|${key}`;
    if (this.nameReadings.has(scopeKey)) return this.nameReadings.get(scopeKey) ?? null;
    // a name that uses itself reads what cannot be told
    if (using.has(scopeKey)) return null;
    const home = definition.scope?.toLowerCase() ?? this.sheetOrder[0] ?? sheet;
    const reading = this.readWith(
      home,
      definition.formula,
      undefined,
      new Set([...using, scopeKey]),
    );
    this.nameReadings.set(scopeKey, reading);
    return reading;
  }

  private readWith(
    ownSheet: string,
    formula: string,
    at: { r: number; c: number } | undefined,
    using: ReadonlySet<string>,
  ): Reading | null {
    const sheet = ownSheet.toLowerCase();
    const areas: Area[] = [];
    const functions = new Set<string>();
    const names = new Set<string>();
    let simple = true;
    let built = false;
    /**
     * for each open parenthesis: a function's arguments (its name, and where
     * each argument's areas start), or a group (where `,` is a union)
     */
    // each call's argument starts (indices into `areas`), and the areas of the calls inside it
    const stack: Array<{ name: string; args: number[]; inner: Array<[number, number]> } | 'group'> =
      [];
    let byPosition = false;
    let afterOperand = false;
    /** the single cell the last token was, for a spill (A1#) */
    let lastCell: { sheet: string; r: number; c: number } | undefined;
    const add = (reading: Reading): void => {
      for (const item of reading.areas) areas.push(item);
      for (const name of reading.functions) functions.add(name);
      for (const name of reading.names) names.add(name);
      if (reading.byPosition) byPosition = true;
    };
    const n = formula.length;
    let i = formula.startsWith('=') ? 1 : 0;
    while (i < n) {
      const ch = formula[i];
      const wasCell = lastCell;
      lastCell = undefined;
      if (WHITESPACE.test(ch)) {
        let j = i;
        while (j < n && WHITESPACE.test(formula[j])) j++;
        // a space between two operands is the intersection operator: it reads both
        if (afterOperand && startsOperand(formula[j])) simple = false;
        i = j;
        continue;
      }
      if (ch === '"') {
        i = skipString(formula, i);
        afterOperand = true;
        continue;
      }
      if (ch === '{') {
        // an array of constants
        let j = i + 1;
        while (j < n && formula[j] !== '}') j = formula[j] === '"' ? skipString(formula, j) : j + 1;
        if (j >= n) return null;
        i = j + 1;
        afterOperand = true;
        continue;
      }
      if (ch === '#') {
        const error = sticky(ERROR_LITERAL, formula, i);
        if (error) {
          i += error[0].length;
          afterOperand = true;
          continue;
        }
        // A1#: the range A1's array spills into
        const spill = wasCell && this.spills.get(positionKey(wasCell.sheet, wasCell.r, wasCell.c));
        if (!spill) return null;
        areas.push(spill);
        simple = false;
        i++;
        afterOperand = true;
        continue;
      }
      if (ch === '(') {
        stack.push('group');
        afterOperand = false;
        i++;
        continue;
      }
      if (ch === ')') {
        const closed = stack.pop();
        if (!closed) return null;
        if (closed !== 'group') {
          const from = closed.args[0];
          if (
            !byPosition &&
            !ORDER_FREE_FUNCTIONS.has(closed.name) &&
            !readsOf(closed.name)?.has('position')
          )
            for (let k = from; k < areas.length; k++) {
              if (closed.inner.some(([a, b]) => k >= a && k < b)) continue;
              const area = areas[k];
              if (area.r1 !== area.r2 || area.c1 !== area.c2) byPosition = true;
            }
          const outer = stack.findLast((open) => open !== 'group');
          if (outer) outer.inner.push([from, areas.length]);
        }
        // a range read further than written, to the shape of another argument
        const stretch = closed !== 'group' && STRETCHES[closed.name];
        if (stretch && closed.args.length > stretch.stretched) {
          const of = (k: number) => areas.slice(closed.args[k], closed.args[k + 1] ?? areas.length);
          const [written, shape] = [of(stretch.stretched), of(stretch.shape)];
          if (written.length !== 1 || shape.length !== 1) return null;
          areas.push(stretchedArea(closed.name, written[0], shape[0]));
          simple = false;
        }
        afterOperand = true;
        i++;
        continue;
      }
      if (ch === ',') {
        // between two references outside a function's arguments: the union operator
        const call = stack.at(-1);
        if (call === undefined || call === 'group') simple = false;
        else call.args.push(areas.length);
        afterOperand = false;
        i++;
        continue;
      }
      if (ch === ':') {
        // a range whose ends are computed (B1:INDEX(B:B,n)): it reads the bounding range of its pieces
        built = true;
        simple = false;
        afterOperand = false;
        i++;
        continue;
      }
      if ('+-*/^&=<>@'.includes(ch)) {
        afterOperand = false;
        i++;
        continue;
      }
      if (ch === '%') {
        afterOperand = true;
        i++;
        continue;
      }
      // [1]Sheet1!A1, '[1]My sheet'!A1, [1]!Name: another workbook's, which no edit here changes
      // (the nineteenth review, should 4): read as nothing, as a constant is
      const external = externalRefEnd(formula, i);
      if (external === null) return null;
      if (external !== undefined) {
        simple = false;
        i = external;
        afterOperand = true;
        continue;
      }
      if (ch === '[') {
        // [Amt] or [@Amt]: a column of the table the formula is in
        const end = skipBrackets(formula, i);
        const own =
          at &&
          [...this.tables.values()].find(
            (table) =>
              table.sheet.toLowerCase() === sheet &&
              at.r >= table.r1 &&
              at.r <= table.r2 &&
              at.c >= table.c1 &&
              at.c <= table.c2,
          );
        const area = own && tableAreas(own, formula.slice(i, end), at);
        if (!area) return null;
        areas.push(plain(area));
        simple = false;
        i = end;
        afterOperand = true;
        continue;
      }
      // a sheet's name before `!`, quoted or not; two of them for a 3-D reference
      const tokenStart = i;
      let sheets: string[] | null | undefined;
      const prefix = sheetPrefixAt(formula, i);
      if (prefix === null) return null;
      if (prefix) {
        sheets = this.sheetsBetween(prefix.last ? `${prefix.first}:${prefix.last}` : prefix.first);
        if (!sheets) return null;
        i = prefix.end;
      }
      if (sheets) {
        if (sheets.length > 1) simple = false;
        const ref = parseRefAt(formula, i);
        if (ref && using.size && !absolute(ref)) return null;
        if (ref) {
          for (const name of sheets)
            areas.push({ sheet: name, r1: ref.r1, c1: ref.c1, r2: ref.r2, c2: ref.c2 });
          if (ref.kind !== 'cell' && oneValueExpected(formula, tokenStart, ref.end, stack))
            functions.add('SINGLE');
          if (ref.kind === 'cell' && sheets.length === 1)
            lastCell = { sheet: sheets[0], r: ref.r1, c: ref.c1 };
          i = ref.end;
          afterOperand = true;
          continue;
        }
        // Sheet1!Rate: a name of that sheet's own (or the workbook's)
        const word = sticky(IDENTIFIER, formula, i);
        if (!word || sheets.length > 1 || formula[i + word[0].length] === '(') return null;
        const reading = this.name(word[0], sheets[0], using);
        if (!reading) return null;
        add(reading);
        names.add(word[0].toLowerCase());
        simple = false;
        i += word[0].length;
        afterOperand = true;
        continue;
      }
      if (isNameChar(formula[i - 1]) || formula[i - 1] === "'") return null;
      const ref = parseRefAt(formula, i);
      if (ref && using.size && !absolute(ref)) return null;
      if (ref) {
        areas.push({ sheet, r1: ref.r1, c1: ref.c1, r2: ref.r2, c2: ref.c2 });
        if (ref.kind === 'cell') lastCell = { sheet, r: ref.r1, c: ref.c1 };
        else if (oneValueExpected(formula, tokenStart, ref.end, stack)) functions.add('SINGLE');
        i = ref.end;
        afterOperand = true;
        continue;
      }
      if (/[\d.]/.test(ch)) {
        const number = sticky(NUMBER, formula, i);
        if (!number) return null;
        i += number[0].length;
        afterOperand = true;
        continue;
      }
      const word = sticky(IDENTIFIER, formula, i);
      if (!word) return null;
      const text = word[0];
      const next = i + text.length;
      if (formula[next] === '(') {
        // a function: Excel's own, with or without the prefix a file stores newer ones with
        const name = text.replace(PREFIX, '').toUpperCase();
        if (/^_xludf\./i.test(text)) return null;
        if (name === 'INDIRECT') {
          // INDIRECT of a constant address reads that address
          const constant = /\(\s*"((?:[^"]|"")*)"\s*\)/y;
          const match = sticky(constant, formula, next);
          const inner = match && this.readWith(sheet, match[1].replace(/""/g, '"'), at, using);
          if (!match || !inner || inner.functions.size) return null;
          add(inner);
          functions.add(name);
          simple = false;
          i = next + match[0].length;
          afterOperand = true;
          continue;
        }
        if (!readsOf(name)) return null;
        functions.add(name);
        if (PREFIX.test(text)) simple = false;
        stack.push({ name, args: [areas.length], inner: [] });
        i = next + 1;
        afterOperand = false;
        continue;
      }
      if (formula[next] === '[') {
        // Sales[Amt]: a table's columns
        const table = this.tables.get(text.toLowerCase());
        if (!table) return null;
        const end = skipBrackets(formula, next);
        const area = tableAreas(table, formula.slice(next, end), at);
        if (!area) return null;
        areas.push(plain(area));
        simple = false;
        i = end;
        afterOperand = true;
        continue;
      }
      if (/^(?:TRUE|FALSE)$/i.test(text)) {
        i = next;
        afterOperand = true;
        continue;
      }
      // a defined name
      const reading = this.name(text, sheet, using);
      if (!reading) return null;
      add(reading);
      names.add(text.toLowerCase());
      simple = false;
      i = next;
      afterOperand = true;
    }
    if (stack.length) return null;
    return {
      areas: built ? [...areas, ...bounding(areas)] : areas,
      functions,
      names,
      simple,
      ...(byPosition ? { byPosition: true as const } : {}),
    };
  }

  /** The sheets a prefix names (one, or each from the first to the last of a 3-D reference), lower-cased; null when one is unknown. */
  private sheetsBetween(prefix: string): string[] | null {
    const colon = prefix.indexOf(':');
    if (colon < 0) {
      const name = prefix.toLowerCase();
      return this.sheetsKnown.has(name) ? [name] : null;
    }
    const from = this.sheetOrder.indexOf(prefix.slice(0, colon).toLowerCase());
    const to = this.sheetOrder.indexOf(prefix.slice(colon + 1).toLowerCase());
    if (from < 0 || to < 0) return null;
    return this.sheetOrder.slice(Math.min(from, to), Math.max(from, to) + 1);
  }
}

/**
 * The functions a formula calls by name, outside its strings, upper-cased and
 * without a prefix: what can still be told of one whose reads are unknown.
 */
export function calledFunctions(formula: string): Set<string> {
  const out = new Set<string>();
  const text = formula.replace(/"(?:[^"]|"")*"/g, '""');
  for (const match of text.matchAll(/([\p{L}_\\][\p{L}\p{N}_.?\\]*)\s*\(/gu))
    out.add(match[1].replace(PREFIX, '').toUpperCase());
  return out;
}

/**
 * Whether a formula calls a volatile function, itself or through a name: by
 * its reading, or, when its reads are unknown, by the functions it names.
 */
export function callsVolatile(reading: Reading | null, formula: string): boolean {
  const calls = reading ? reading.functions : calledFunctions(formula);
  return [...calls].some((name) => VOLATILE_FUNCTIONS.has(name));
}

/** Whether a formula's value can change with nothing changed: a volatile function, or reads unknown. */
export function isVolatile(reading: Reading | null): boolean {
  return !reading || [...reading.functions].some((name) => VOLATILE_FUNCTIONS.has(name));
}

/**
 * Whether a formula reads in this way (excel-functions.ts), itself or through
 * a name: by a function it calls that does, or one whose reading cannot be
 * told (INDIRECT of a constant address), or reads unknown.
 */
export function readsAs(reading: Reading | null, kind: ReadingKind): boolean {
  return (
    !reading ||
    (kind === 'position' && !!reading.byPosition) ||
    [...reading.functions].some((name) => {
      const kinds = readsOf(name);
      return !kinds || kinds.has(kind);
    })
  );
}

/** Whether a formula's value hangs on which rows show: SUBTOTAL or AGGREGATE, or reads unknown. */
export function seesVisibility(reading: Reading | null): boolean {
  return readsAs(reading, 'visibility');
}

/**
 * Cells (by `positionKey`) by sheet and column, each column's rows sorted:
 * whether an area holds one, and which, found without expanding the area.
 */
export class FedIndex {
  private readonly sheets = new Map<string, { cols: number[]; rows: Map<number, number[]> }>();

  constructor(fed: Iterable<string>) {
    const raw = new Map<string, Map<number, number[]>>();
    for (const key of fed) {
      const last = key.lastIndexOf('|');
      const middle = key.lastIndexOf('|', last - 1);
      const sheet = key.slice(0, middle);
      const r = Number(key.slice(middle + 1, last));
      const c = Number(key.slice(last + 1));
      let cols = raw.get(sheet);
      if (!cols) raw.set(sheet, (cols = new Map()));
      const rows = cols.get(c);
      if (rows) rows.push(r);
      else cols.set(c, [r]);
    }
    for (const [sheet, cols] of raw) {
      for (const rows of cols.values()) rows.sort((a, b) => a - b);
      this.sheets.set(sheet, { cols: [...cols.keys()].toSorted((a, b) => a - b), rows: cols });
    }
  }

  holdsOne(area: Area): boolean {
    const sheet = this.sheets.get(area.sheet);
    if (!sheet) return false;
    for (let k = lowerBound(sheet.cols, area.c1); k < sheet.cols.length; k++) {
      const c = sheet.cols[k];
      if (c > area.c2) break;
      const rows = sheet.rows.get(c) ?? [];
      const at = lowerBound(rows, area.r1);
      if (at < rows.length && rows[at] <= area.r2) return true;
    }
    return false;
  }

  /** Each cell the area holds, by `positionKey`. */
  each(area: Area, visit: (key: string) => void): void {
    const sheet = this.sheets.get(area.sheet);
    if (!sheet) return;
    for (let k = lowerBound(sheet.cols, area.c1); k < sheet.cols.length; k++) {
      const c = sheet.cols[k];
      if (c > area.c2) break;
      const rows = sheet.rows.get(c) ?? [];
      for (let at = lowerBound(rows, area.r1); at < rows.length && rows[at] <= area.r2; at++)
        visit(`${area.sheet}|${rows[at]}|${c}`);
    }
  }
}

function lowerBound(sorted: number[], value: number): number {
  let lo = 0;
  let hi = sorted.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (sorted[mid] < value) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * A dependency graph that sees some formulas whole (HyperFormula's): it
 * says which, and what a set of cells feeds through them.
 */
export interface DependencyGraph {
  /** whether the graph holds all of what the formula at `pos` reads, given what the reader found */
  holds(pos: Pos, reading: Reading): boolean;
  /** the cells given and every formula cell they feed through the graph, by `positionKey` */
  dependents(starts: Pos[]): Set<string>;
}

/**
 * Every cell reached from `starts`, by `positionKey`: the cells themselves,
 * every formula that reads one of them, and every formula that reads one of
 * those, to a fixed point. A formula whose reads are unknown is reached by
 * any start. With a graph, the formulas it holds whole are followed through
 * it, and the reader follows the rest; without one, the reader follows all.
 * The one way a change, a mark or a hidden row spreads.
 */
export function reach(
  model: WorkbookModel,
  starts: Pos[],
  graph?: DependencyGraph,
  reader = new FormulaReader(model),
): Set<string> {
  const fed = new Set(starts.map((pos) => positionKey(pos.sheet, pos.r, pos.c)));
  if (!starts.length) return fed;
  const always: Pos[] = [];
  /** formulas the reader follows: each reads a single cell (by key) or areas */
  const byCell = new Map<string, Pos[]>();
  let byArea: Array<{ pos: Pos; key: string; areas: Area[] }> = [];
  for (const sheet of model.sheets)
    for (const cell of cellList(sheet)) {
      if (!cell.formula) continue;
      const pos = { sheet: sheet.name, r: cell.r, c: cell.c };
      const reading = reader.read(sheet.name, cell.formula, cell);
      if (!reading) {
        always.push(pos);
        continue;
      }
      // an array formula fills cells the graph does not tie to it: the reader follows it
      if (graph && !cell.array && !cell.spill && graph.holds(pos, reading)) continue;
      const key = positionKey(sheet.name, cell.r, cell.c);
      const ranges = reading.areas.filter((area) => area.r1 !== area.r2 || area.c1 !== area.c2);
      for (const area of reading.areas) {
        if (area.r1 !== area.r2 || area.c1 !== area.c2) continue;
        const from = positionKey(area.sheet, area.r1, area.c1);
        const list = byCell.get(from);
        if (list) list.push(pos);
        else byCell.set(from, [pos]);
      }
      if (ranges.length) byArea.push({ pos, key, areas: ranges });
    }
  const queue: string[] = [];
  const feed = (keys: Iterable<string>): void => {
    for (const key of keys)
      if (!fed.has(key)) {
        fed.add(key);
        queue.push(key);
      }
  };
  const spreadThrough = (pos: Pos): void => {
    const key = positionKey(pos.sheet, pos.r, pos.c);
    if (fed.has(key)) return;
    if (graph) feed(graph.dependents([pos]));
    else feed([key]);
  };
  for (const item of fed) queue.push(item);
  for (const pos of always) spreadThrough(pos);
  if (graph) feed(graph.dependents(starts));
  for (;;) {
    for (let key = queue.pop(); key !== undefined; key = queue.pop())
      for (const pos of byCell.get(key) ?? []) spreadThrough(pos);
    // the formulas reading ranges, once nothing more is reached cell by cell
    const index = new FedIndex(fed);
    const still: typeof byArea = [];
    let grew = false;
    for (const item of byArea) {
      if (fed.has(item.key)) continue;
      if (!item.areas.some((area) => index.holdsOne(area))) {
        still.push(item);
        continue;
      }
      spreadThrough(item.pos);
      grew = true;
    }
    byArea = still;
    if (!grew && !queue.length) break;
  }
  return fed;
}
