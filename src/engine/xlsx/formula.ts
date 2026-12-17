/**
 * Formula reference scanning and rewriting.
 *
 * We do not need a full Excel grammar: we need to find every cell/range
 * reference (optionally sheet-qualified) so that we can
 *   - rewrite references when rows/columns are inserted or deleted,
 *   - compare formulas independent of where they sit (relative signature),
 *   - compare formula "shapes" for alignment,
 *   - count, and follow, the cells formulas reference (the formula budget below).
 */
import { forward } from '../common/must';
import { colToLetters, lettersToCol, MAX_COL, MAX_ROW, quoteSheetName } from './a1';
import { isEmptyCell, type SheetModel, type WorkbookModel, cellList } from './types';

export interface RefToken {
  start: number;
  end: number;
  /** Sheet name (unquoted) if the reference was sheet-qualified. */
  sheet?: string;
  kind: 'cell' | 'range' | 'cols' | 'rows';
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  absR1: boolean;
  absC1: boolean;
  absR2: boolean;
  absC2: boolean;
}

export type ParsedRef = Omit<RefToken, 'start' | 'sheet'>;

/** An unquoted sheet's name before `!`, or two around `:` (a 3-D reference: a name never holds a colon). */
const RE_SHEET_UNQUOTED = /([A-Za-z_À-￿][\w.À-￿]*(?::[A-Za-z_À-￿][\w.À-￿]*)?)!/y;
const RE_CELL = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const RE_CELL2 = /:(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const RE_COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y;
const RE_ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})/y;
const RE_NUMBER = /\d*\.?\d+(?:[eE][+-]?\d+)?/y;
const RE_IDENT = /[A-Za-z_\\$À-￿][\w.$À-￿]*/y;
const RE_ERROR = /#[A-Z0-9/]+[!?]?/y;

function isNameChar(ch: string | undefined): boolean {
  return !!ch && /[\w.$À-￿]/.test(ch);
}

/** Whether a reference may end before this character (not inside a name or a function call). */
function endsReference(next: string | undefined): boolean {
  return !isNameChar(next) && next !== '(';
}

function stickyMatch(re: RegExp, text: string, pos: number): RegExpExecArray | null {
  re.lastIndex = pos;
  return re.exec(text);
}

function isRow(r: number): boolean {
  return r >= 1 && r <= MAX_ROW;
}

/** A row range such as 1:5 at `pos`. */
function parseRowsAt(formula: string, pos: number): ParsedRef | null {
  const match = stickyMatch(RE_ROWS, formula, pos);
  if (!match) return null;
  const end = pos + match[0].length;
  if (!endsReference(formula[end])) return null;
  const r1 = Number(match[2]);
  const r2 = Number(match[4]);
  if (!isRow(r1) || !isRow(r2)) return null;
  return {
    end,
    kind: 'rows',
    r1,
    r2,
    c1: 1,
    c2: MAX_COL,
    absR1: !!match[1],
    absR2: !!match[3],
    absC1: true,
    absC2: true,
  };
}

/** A cell such as $B7, or a range such as B2:C9, at `pos`. */
function parseCellOrRangeAt(formula: string, pos: number): ParsedRef | null {
  const first = stickyMatch(RE_CELL, formula, pos);
  if (!first) return null;
  const end = pos + first[0].length;
  const c1 = lettersToCol(first[2]);
  const r1 = Number(first[4]);
  if (c1 > MAX_COL || !isRow(r1)) return null;
  const second = stickyMatch(RE_CELL2, formula, end);
  if (second) {
    const rangeEnd = end + second[0].length;
    const c2 = lettersToCol(second[2]);
    const r2 = Number(second[4]);
    if (endsReference(formula[rangeEnd]) && c2 <= MAX_COL && isRow(r2)) {
      return {
        end: rangeEnd,
        kind: 'range',
        r1,
        c1,
        r2,
        c2,
        absC1: !!first[1],
        absR1: !!first[3],
        absC2: !!second[1],
        absR2: !!second[3],
      };
    }
  }
  // "A1!" is a sheet called A1, not a cell
  if (!endsReference(formula[end]) || formula[end] === '!') return null;
  return {
    end,
    kind: 'cell',
    r1,
    c1,
    r2: r1,
    c2: c1,
    absC1: !!first[1],
    absR1: !!first[3],
    absC2: !!first[1],
    absR2: !!first[3],
  };
}

/** A column range such as A:C at `pos`. */
function parseColsAt(formula: string, pos: number): ParsedRef | null {
  const match = stickyMatch(RE_COLS, formula, pos);
  if (!match) return null;
  const end = pos + match[0].length;
  if (!endsReference(formula[end])) return null;
  const c1 = lettersToCol(match[2]);
  const c2 = lettersToCol(match[4]);
  if (c1 > MAX_COL || c2 > MAX_COL) return null;
  return {
    end,
    kind: 'cols',
    c1,
    c2,
    r1: 1,
    r2: MAX_ROW,
    absC1: !!match[1],
    absC2: !!match[3],
    absR1: true,
    absR2: true,
  };
}

/** Try to parse a reference (without sheet prefix) at position pos. */
export function parseRefAt(formula: string, pos: number): ParsedRef | null {
  return parseRowsAt(formula, pos) ?? parseCellOrRangeAt(formula, pos) ?? parseColsAt(formula, pos);
}

/** The position just after a string literal that opens at `pos` ("" is an escaped quote). */
export function skipString(formula: string, pos: number): number {
  let i = pos + 1;
  while (i < formula.length) {
    if (formula[i] === '"') {
      if (formula[i + 1] !== '"') break;
      i += 2;
      continue;
    }
    i++;
  }
  return i + 1;
}

/** A quoted sheet name opening at `pos`: the name ('' is an escaped quote) and where the closing quote is. */
export function readQuotedName(formula: string, pos: number): { name: string; close: number } {
  let i = pos + 1;
  let name = '';
  while (i < formula.length) {
    if (formula[i] === "'") {
      if (formula[i + 1] !== "'") break;
      name += "'";
      i += 2;
      continue;
    }
    name += formula[i];
    i++;
  }
  return { name, close: i };
}

/**
 * Where text in brackets opening at `pos` ends: a structured reference's
 * column names (Sales[FY24], Sales[[#This Row],[FY24]], with ' escaping the
 * next character) or an external workbook's number ([1]Sheet1!A5).
 */
export function skipBrackets(formula: string, pos: number): number {
  let depth = 0;
  for (let i = pos; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === "'") i++;
    else if (ch === '[') depth++;
    else if (ch === ']' && --depth === 0) return i + 1;
  }
  return formula.length;
}

/** Find all cell/range references in a formula (formula text without leading '='). */
export function scanRefs(formula: string): RefToken[] {
  const out: RefToken[] = [];
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      i = forward(skipString(formula, i), i, 'the formula scan');
      continue;
    }
    if (ch === '[') {
      // a column's name in brackets is never a cell, even FY24
      i = forward(skipBrackets(formula, i), i, 'the formula scan');
      continue;
    }
    if (ch === '#') {
      // error literal like #REF! or #N/A
      const error = stickyMatch(RE_ERROR, formula, i);
      i += error ? error[0].length : 1;
      continue;
    }
    if (ch === "'") {
      const { name, close } = readQuotedName(formula, i);
      if (formula[close] === "'" && formula[close + 1] === '!') {
        const ref = parseRefAt(formula, close + 2);
        if (ref) {
          out.push({ ...ref, start: i, sheet: name });
          i = forward(ref.end, i, 'the formula scan');
          continue;
        }
      }
      i = close + 1;
      continue;
    }
    const previous = i > 0 ? formula[i - 1] : undefined;
    const atBoundary = !isNameChar(previous) && previous !== "'";
    if (!atBoundary || !/[A-Za-z_$\dÀ-￿]/.test(ch)) {
      i++;
      continue;
    }
    const unquotedSheet = stickyMatch(RE_SHEET_UNQUOTED, formula, i);
    if (unquotedSheet) {
      const ref = parseRefAt(formula, i + unquotedSheet[0].length);
      // [1]Sheet1!A5 is a cell of another workbook (the first external link), not of this one's
      // Sheet1: no reference here (found by the reference scan's test, reference-scan.test.ts)
      if (ref && previous === ']') {
        i = forward(ref.end, i, 'the formula scan');
        continue;
      }
      if (ref) {
        out.push({ ...ref, start: i, sheet: unquotedSheet[1] });
        i = forward(ref.end, i, 'the formula scan');
        continue;
      }
    }
    const ref = parseRefAt(formula, i);
    if (ref) {
      out.push({ ...ref, start: i });
      i = forward(ref.end, i, 'the formula scan');
      continue;
    }
    // a number or a name (function, defined name): skip it whole
    const word = stickyMatch(/\d|\./.test(ch) ? RE_NUMBER : RE_IDENT, formula, i);
    i += word ? word[0].length : 1;
  }
  return out;
}

function cellText(r: number, c: number, absR: boolean, absC: boolean): string {
  return `${absC ? '$' : ''}${colToLetters(c)}${absR ? '$' : ''}${r}`;
}

export function refText(ref: Omit<RefToken, 'start' | 'end'>, sheetName?: string): string {
  const prefix = sheetName !== undefined ? `${quoteSheetName(sheetName)}!` : '';
  switch (ref.kind) {
    case 'cell':
      return prefix + cellText(ref.r1, ref.c1, ref.absR1, ref.absC1);
    case 'range': {
      const from = cellText(ref.r1, ref.c1, ref.absR1, ref.absC1);
      const to = cellText(ref.r2, ref.c2, ref.absR2, ref.absC2);
      return `${prefix}${from}:${to}`;
    }
    case 'cols': {
      const from = `${ref.absC1 ? '$' : ''}${colToLetters(ref.c1)}`;
      const to = `${ref.absC2 ? '$' : ''}${colToLetters(ref.c2)}`;
      return `${prefix}${from}:${to}`;
    }
    case 'rows':
      return `${prefix}${ref.absR1 ? '$' : ''}${ref.r1}:${ref.absR2 ? '$' : ''}${ref.r2}`;
  }
}

/** Replace every reference token using a callback that returns new text (or null to keep). */
export function rewriteRefs(formula: string, replace: (ref: RefToken) => string | null): string {
  const refs = scanRefs(formula);
  if (!refs.length) return formula;
  let out = '';
  let pos = 0;
  for (const ref of refs) {
    out += formula.slice(pos, ref.start);
    out += replace(ref) ?? formula.slice(ref.start, ref.end);
    pos = ref.end;
  }
  return out + formula.slice(pos);
}

/**
 * The lines both sides of a merge added past the starting point's end, which
 * the merge keeps as one run (merge-axis.ts `appendedLines`), seen from one
 * side: a range that side stretched from its data over its own added lines,
 * to the last of them, means "through the last record", so it reaches the run's
 * last line with content inside the range's span on the other axis
 * (the tenth review, should 3).
 */
export interface AppendedRun {
  /** the run's first and last line in the result */
  start: number;
  end: number;
  /** the first and last of the side's own lines in the run */
  first: number;
  last: number;
  /** for each line of the run, where on the other axis this side and the other have content (result positions) */
  mine: ReadonlyMap<number, readonly number[]>;
  theirs: ReadonlyMap<number, readonly number[]>;
}

/**
 * Ranges moved through an appended run since the count was started, as the
 * merge names them in a notice: `carried`, reaching a record the other side added;
 * `before`, ending just before the run and covering none of it, left as it is.
 * Counted while moving one formula (merge-cells.ts), which is synchronous.
 */
export const runReads: {
  carried: number;
  before: number;
  /** references to one cell of a record moved elsewhere, now pointing where the record went */
  followed: number;
  /** the merged cell of the formula being moved: its own line is no record it ends before */
  own?: { r: number; c: number };
} = { carried: 0, before: 0, followed: 0 };

/**
 * Maps positions along one axis (rows or columns) from an old layout to a new one.
 * `map[old] = new` (1-based); 0 means the old position was deleted.
 * Positions beyond the mapped range shift by `tailShift`.
 */
export class AxisMap {
  constructor(
    private readonly map: number[],
    private readonly tailShift: number,
    private readonly run?: AppendedRun,
    /**
     * Deleted positions that are a record moved elsewhere, to where the record is: a reference
     * to one cell of the record follows it there (must 1, should 2); a range's ends do not
     */
    private readonly records?: ReadonlyMap<number, number>,
  ) {}

  /** The map with `records` added: each deleted position given, where its record went. */
  withRecords(records: ReadonlyMap<number, number>): AxisMap {
    const kept = new Map(this.records);
    for (const [from, to] of records) if (this.get(from) === null) kept.set(from, to);
    return kept.size ? new AxisMap(this.map, this.tailShift, this.run, kept) : this;
  }

  /** Where one cell's position goes: as `get`, or, deleted, where its record was moved. */
  record(old: number): number | null {
    return this.get(old) ?? this.records?.get(old) ?? null;
  }

  /** Past this position every position shifts by the same amount (range-records.ts). */
  get extent(): number {
    return this.map.length;
  }

  static identity(): AxisMap {
    return new AxisMap([], 0);
  }

  /** Whether every position maps to itself. */
  isIdentity(): boolean {
    return this.tailShift === 0 && this.map.every((to, from) => from === 0 || to === from);
  }

  get(old: number): number | null {
    if (old < this.map.length) {
      const mapped = this.map[old];
      return mapped > 0 ? mapped : null;
    }
    return old + this.tailShift;
  }

  /** First surviving position in [a, b], mapped. */
  rangeStart(a: number, b: number): number | null {
    for (let x = a; x <= b; x++) {
      const mapped = this.get(x);
      if (mapped !== null) return mapped;
      if (x >= this.map.length) break;
    }
    return null;
  }

  /**
   * Last surviving position in [a, b], mapped. Given `across`, the range's
   * span on the other axis in the result, a range from before the side's
   * added lines to the last of them with content in that span reaches the last line of the run with
   * content in that span (AppendedRun); without it nothing stretches.
   */
  rangeEnd(a: number, b: number, across?: readonly [number, number], own?: number): number | null {
    const end = this.lastSurviving(a, b);
    const run = this.run;
    if (!run || !across || end === null) return end;
    const within = (lines: ReadonlyMap<number, readonly number[]>, line: number) =>
      lines.get(line)?.some((at) => at >= across[0] && at <= across[1]) ?? false;
    const inside = (line: number) => within(run.mine, line) || within(run.theirs, line);
    // from before the side's added lines to the last of them with its content in the span
    const mineAfter = [...run.mine.keys()].some((line) => line > end && within(run.mine, line));
    if (a < run.first && b >= run.first && !mineAfter) {
      let last = end;
      for (let line = end + 1; line <= run.end; line++) if (inside(line)) last = line;
      // named when it now reads a record the other side added
      for (let line = run.start; line <= last; line++)
        if (within(run.theirs, line) && !this.holdsMoved(line)) {
          runReads.carried++;
          break;
        }
      return last;
    }
    // a line other than the formula's own: written in a line a side added, reading the data
    // above, it is that line's content, not a formula stopping short of records (minor 10)
    // nor a line holding a record a sort moved there: no record was added (the twentieth review, r09 M)
    const lines = [...run.mine.keys(), ...run.theirs.keys()].filter(
      (line) => line !== own && !this.holdsMoved(line),
    );
    if (a < b && end === run.start - 1 && lines.some(inside)) runReads.before++;
    return end;
  }

  /** Whether a line of the result holds a record moved there from one of this side's lines. */
  private holdsMoved(line: number): boolean {
    if (!this.records) return false;
    for (const to of this.records.values()) if (to === line) return true;
    return false;
  }

  private lastSurviving(a: number, b: number): number | null {
    if (b >= this.map.length) return this.get(b);
    for (let x = b; x >= a; x--) {
      const mapped = this.get(x);
      if (mapped !== null) return mapped;
    }
    return null;
  }
}

export interface SheetTransform {
  /** New sheet name, or null if the sheet no longer exists. */
  newName: string | null;
  rows: AxisMap;
  cols: AxisMap;
}

export type TransformLookup = (sheetName: string) => SheetTransform | undefined;

export function lookupAnyCase(lookup: TransformLookup, name: string): SheetTransform | undefined {
  return lookup(name) ?? lookup(name.toLowerCase()) ?? lookup(name.toUpperCase());
}

/** A reference moved by a transform; null when what it pointed at was deleted. */
export function transformRef(ref: RefToken, transform: SheetTransform): RefToken | null {
  const moved = transformRefUnclamped(ref, transform);
  return moved && withinGrid(ref, moved);
}

/**
 * A reference moved, held to Excel's grid as Excel holds it (the nineteenth
 * review, must 2): a range that ran to the last row or column still does,
 * an insert neither pushing it past nor a delete pulling it short; a range's
 * end pushed past is clipped there; a cell or a range's start pushed off the
 * grid is #REF! (null).
 */
function withinGrid(ref: RefToken, moved: RefToken): RefToken | null {
  const out = { ...moved };
  if (ref.kind !== 'cols') {
    if (ref.r2 >= MAX_ROW && ref.kind !== 'cell') out.r2 = MAX_ROW;
    else if (ref.kind !== 'cell') out.r2 = Math.min(out.r2, MAX_ROW);
    if (out.r1 > MAX_ROW || out.r2 > MAX_ROW) return null;
  }
  if (ref.kind !== 'rows') {
    if (ref.c2 >= MAX_COL && ref.kind !== 'cell') out.c2 = MAX_COL;
    else if (ref.kind !== 'cell') out.c2 = Math.min(out.c2, MAX_COL);
    if (out.c1 > MAX_COL || out.c2 > MAX_COL) return null;
  }
  return out;
}

function transformRefUnclamped(ref: RefToken, transform: SheetTransform): RefToken | null {
  if (ref.kind === 'cell') {
    const r = transform.rows.record(ref.r1);
    const c = transform.cols.record(ref.c1);
    if (r === null || c === null) return null;
    if (transform.rows.get(ref.r1) === null || transform.cols.get(ref.c1) === null)
      runReads.followed++;
    return { ...ref, r1: r, r2: r, c1: c, c2: c };
  }
  const moved = { ...ref };
  // each axis's span unstretched, the other's limit for a range carried through added lines
  const rowsPlain: [number, number] =
    ref.kind === 'cols'
      ? [1, Infinity]
      : [
          transform.rows.rangeStart(ref.r1, ref.r2) ?? 0,
          transform.rows.rangeEnd(ref.r1, ref.r2) ?? 0,
        ];
  const colsPlain: [number, number] =
    ref.kind === 'rows'
      ? [1, Infinity]
      : [
          transform.cols.rangeStart(ref.c1, ref.c2) ?? 0,
          transform.cols.rangeEnd(ref.c1, ref.c2) ?? 0,
        ];
  // a range shrinks to the rows and columns that survive
  if (ref.kind !== 'cols') {
    const first = transform.rows.rangeStart(ref.r1, ref.r2);
    const last = transform.rows.rangeEnd(ref.r1, ref.r2, colsPlain, runReads.own?.r);
    if (first === null || last === null) return null;
    moved.r1 = first;
    moved.r2 = last;
  }
  if (ref.kind !== 'rows') {
    const first = transform.cols.rangeStart(ref.c1, ref.c2);
    const last = transform.cols.rangeEnd(ref.c1, ref.c2, rowsPlain, runReads.own?.c);
    if (first === null || last === null) return null;
    moved.c1 = first;
    moved.c2 = last;
  }
  return moved;
}

/**
 * Rewrite a formula's references for a structural change (rows/cols inserted,
 * deleted or moved; sheets renamed or removed), the way Excel would.
 */
export function transformFormula(
  formula: string,
  ownSheet: string,
  lookup: TransformLookup,
): string {
  return rewriteRefs(formula, (ref) => movedRefText(ref, ownSheet, lookup));
}

/**
 * One reference rewritten for a structural change, as `transformFormula`
 * rewrites each: its new text, '#REF!', or null when it is written as it was.
 */
export function movedRefText(
  ref: RefToken,
  ownSheet: string,
  lookup: TransformLookup,
): string | null {
  // a 3-D reference (its sheet "Jan:Mar"): rows and columns moved on one sheet do not move it,
  // as Excel keeps it; its end sheets renamed are renamed in it, and one gone is #REF!
  if (ref.sheet?.includes(':')) {
    const ends = ref.sheet.split(':').map((name) => {
      const transform = lookupAnyCase(lookup, name);
      return transform ? transform.newName : name;
    });
    if (ends.includes(null)) return '#REF!';
    const renamed = ends.join(':');
    return renamed === ref.sheet ? null : refText(ref, renamed);
  }
  const transform = lookupAnyCase(lookup, ref.sheet ?? ownSheet);
  if (!transform) return null;
  if (transform.newName === null) return '#REF!';
  const moved = transformRef(ref, transform);
  if (!moved) return '#REF!';
  // a reference nothing moved or renamed keeps its text as written (quotes and all): a
  // formula the change did not touch is written as it was, so what is known of it, a
  // "not recalculated" mark for one, still finds it the same
  const unmoved =
    moved.r1 === ref.r1 &&
    moved.r2 === ref.r2 &&
    moved.c1 === ref.c1 &&
    moved.c2 === ref.c2 &&
    (ref.sheet === undefined || transform.newName === ref.sheet);
  if (unmoved) return null;
  return refText(moved, ref.sheet !== undefined ? transform.newName : undefined);
}

/**
 * A formula as Excel fills it `dr` rows down and `dc` columns across: its
 * relative references move, its absolute ones stay; one moved off the sheet
 * is #REF!.
 */
export function offsetFormula(formula: string, dr: number, dc: number): string {
  if (!dr && !dc) return formula;
  return rewriteRefs(formula, (ref) => {
    const moved = { ...ref };
    if (ref.kind !== 'cols') {
      if (!ref.absR1) moved.r1 += dr;
      if (!ref.absR2) moved.r2 += dr;
    }
    if (ref.kind !== 'rows') {
      if (!ref.absC1) moved.c1 += dc;
      if (!ref.absC2) moved.c2 += dc;
    }
    if (Math.min(moved.r1, moved.r2, moved.c1, moved.c2) < 1) return '#REF!';
    return refText(moved, ref.sheet);
  });
}

/** An unquoted sheet's name before `!`, or two of them around `:` (a 3-D reference). */
const UNQUOTED_SHEET = /[\p{L}_\\][\p{L}\p{N}_.\\]*(?::[\p{L}_\\][\p{L}\p{N}_.\\]*)?!/uy;

/**
 * Canonical text for comparing formulas, as Excel reads them: upper-case and
 * no whitespace outside string literals, and every sheet's name quoted
 * ('S1'!B5 and S1!B5 read alike, and a name that looks like a cell is quoted
 * when written).
 */
export function canonicalFormula(formula: string): string {
  let out = '';
  let inString = false;
  // by UTF-16 unit, as Excel stores the text
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"') inString = !inString;
    if (inString) {
      out += ch;
      continue;
    }
    if (ch === "'") {
      const { name, close } = readQuotedName(formula, i);
      out += `'${name.toUpperCase().replaceAll("'", "''")}'`;
      i = close;
      continue;
    }
    if (/\s/.test(ch)) continue;
    UNQUOTED_SHEET.lastIndex = i;
    const sheet = !/[\p{L}\p{N}_.\\#$]/u.test(formula[i - 1] ?? '') && UNQUOTED_SHEET.exec(formula);
    if (sheet) {
      out += `'${sheet[0].slice(0, -1).toUpperCase()}'!`;
      i += sheet[0].length - 1;
      continue;
    }
    out += ch.toUpperCase();
  }
  return out.startsWith('=') ? out.slice(1) : out;
}

/** Whether two formulas read alike: the same but for case, spacing and how sheets' names are quoted. */
export function sameFormula(a: string, b: string): boolean {
  return a === b || canonicalFormula(a) === canonicalFormula(b);
}

/**
 * Whether `is` is the formula `was` (on `ownSheet`) moved through one
 * side's own row, column and sheet changes, `lookup`: the one answer to
 * "did this side change this formula". SUM(B2:B4) on a side that deleted row
 * 2 is SUM(B2:B3) there, and a reference to another sheet shifted by that
 * side's delete there is no edit; the same text where the side moved what it
 * reads is one. The diff (classify), the merge's conflict finder, what a
 * merge or an edit recalculates (changed.ts) and the merge's self-check all
 * ask this.
 */
export function onlyMoved(
  was: string,
  ownSheet: string,
  lookup: TransformLookup,
  is: string,
): boolean {
  return sameFormula(transformFormula(was, ownSheet, lookup), is);
}

function sheetPrefix(ref: RefToken, sheetAlias?: (name: string) => string): string {
  if (!ref.sheet) return '';
  const name = sheetAlias ? sheetAlias(ref.sheet) : ref.sheet;
  return `${name.toUpperCase()}!`;
}

/**
 * Formula in relative R1C1 terms: relative references become offsets, so the
 * same formula filled down a column or across a row has one signature, and a
 * formula that only moved because rows were inserted above it is unchanged.
 * `sheetAlias` maps a referenced sheet name to the name it should be compared
 * under (used when that sheet was renamed between versions).
 *
 * Given `ownSheet` (the formula's own sheet), a reference to another sheet
 * counts by its sheet and its shape only, not by the row and column it points
 * at: where it points depends on that sheet's rows, not on this one's, so a row
 * inserted or deleted there does not make this sheet's rows look changed.
 *
 * Given `otherSheetsAsWritten`, a reference that names a sheet is kept as
 * written, not read from the formula's row: a row cut and pasted elsewhere
 * keeps where its references to other sheets point (moved-rows.ts).
 */
export function relativeSignature(
  formula: string,
  r: number,
  c: number,
  sheetAlias?: (name: string) => string,
  ownSheet?: string,
  otherSheetsAsWritten = false,
): string {
  const own = ownSheet?.toUpperCase();
  const row = (value: number, absolute: boolean): string =>
    `R${absolute ? value : `[${value - r}]`}`;
  const col = (value: number, absolute: boolean): string =>
    `C${absolute ? value : `[${value - c}]`}`;
  return rewriteRefs(canonicalFormula(formula), (ref) => {
    if (otherSheetsAsWritten && ref.sheet) return null;
    const prefix = sheetPrefix(ref, sheetAlias);
    if (own !== undefined && ref.sheet && ref.sheet.toUpperCase() !== own)
      return `${prefix}¤${ref.kind}`;
    const from = row(ref.r1, ref.absR1) + col(ref.c1, ref.absC1);
    switch (ref.kind) {
      case 'cell':
        return prefix + from;
      case 'cols':
        return `${prefix}${col(ref.c1, ref.absC1)}:${col(ref.c2, ref.absC2)}`;
      case 'rows':
        return `${prefix}${row(ref.r1, ref.absR1)}:${row(ref.r2, ref.absR2)}`;
      case 'range':
        return `${prefix}${from}:${row(ref.r2, ref.absR2)}${col(ref.c2, ref.absC2)}`;
    }
  });
}

/** Formula with every reference replaced by a placeholder (for fuzzy alignment). */
export function shapeSignature(formula: string, sheetAlias?: (name: string) => string): string {
  return rewriteRefs(canonicalFormula(formula), (ref) => `${sheetPrefix(ref, sheetAlias)}¤`);
}

/**
 * Formula with every reference, to whichever sheet, and every #REF! replaced
 * by one placeholder: what pairs a sheet's rows and columns where nothing
 * matches exactly. A reference to another sheet whose row was deleted is
 * written #REF! without its sheet (as Excel writes it), so its formula still
 * pairs with the one it was; the change to it is shown, not a deleted row.
 */
export function lineShapeSignature(formula: string): string {
  return rewriteRefs(canonicalFormula(formula), () => '¤').replaceAll('#REF!', '¤');
}

// ---------------------------------------------------------------------------
// The formula budget
//
// Recalculating a workbook and tracing its formulas both cost in proportion
// to the cells its formulas reference, which the limits on a file do not
// bound: a 20 KB file can hold thousands of formulas that each reference a
// million cells. So the engine counts, before it recalculates or traces, the
// work the formulas would make, and beyond one budget it does neither: the
// file is still accepted, and every result that would hold recalculated
// values or traced references says instead that the engine did not look.
//
// The work is counted from the model without expanding a range:
//   - every reference of every formula adds its area to `references` (a
//     whole column or row at the used size of the sheet it names);
//   - `emptyCells` is at most the empty cells those references span, each
//     counted once however many formulas reference it: for each sheet, the
//     smaller of the references into it and the empty cells the references
//     cover (see WorkTally).
// An empty cell referenced costs a calculation engine a new vertex (measured
// on HyperFormula 3.5: about 650 bytes and 0.9 microseconds) and a trace a
// new key; each reference costs an edge and a step (up to about 60 bytes and
// 0.2 microseconds, for ranges no two formulas share). So the budget limits
// `emptyCells + references / REFERENCES_PER_UNIT`: at most about a million
// empty cells, or eight million references. `benchmarks/engine/cases/
// formulas.ts` builds the costliest workbook within it for every operation
// that recalculates or traces.
// ---------------------------------------------------------------------------

/** How many references of formulas cost as much as one empty cell referenced. */
export const REFERENCES_PER_UNIT = 8;

/**
 * How many references to a range another formula already reads cost as much
 * as one empty cell referenced, for the calculation engine. It keeps one
 * vertex for a range however many formulas read it, so a range read again
 * costs time only, no memory: measured on HyperFormula 3.5 at the ninth
 * review's shape (a SUMIFS over two whole columns on each of N rows), about
 * 0.16 microseconds per cell read again and 2 MB per thousand rows. 32 of
 * them in a unit lets 32 million in: SUMIFS or lookups over whole columns on
 * each of 4,000 rows, about 5 seconds to build. That is the costliest kind
 * of reading measured (the conditional functions); the others are weighed
 * against it by what they were measured to cost per call (READ_COSTS in
 * recalc.ts): an INDEX or a SUM over a range read again counts less.
 */
export const REPEATS_PER_UNIT = 32;

/**
 * What a range one row longer than one already read, from the same start,
 * costs beyond its new row, in references: the calculation engine builds it
 * from the shorter one (HyperFormula 3.5 does), so a running total
 * (SUM($A$1:A9)) does not read its whole range. Measured over a whole edit
 * of running totals: about 5 KB a row (975 MB at 120,000 rows, 1.63 GB at
 * 245,000), 8 units, against 0.7 KB in the engine for a formula with no range.
 */
export const EXTENDED_RANGE = 64;

/** The most work the formulas of a workbook may make before the engine stops recalculating and tracing them. */
export const FORMULA_WORK_BUDGET = 1_000_000;

/** Said by every result that would hold traced references, when the engine did not trace them. */
export const TRACE_SKIPPED =
  'The workbook’s formulas reference more cells than the engine traces, so the links between cells through formulas were not followed.';

/** A rectangle of cells a formula references, its rows and columns in order. */
export interface RefRect {
  /** the sheet the reference names, or the formula's own sheet */
  sheet: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  /** whole columns (rows run to the end of the sheet) or whole rows (columns do) */
  whole?: 'cols' | 'rows';
}

/** The text between two references that makes one range of them: a colon, perhaps spaced. */
const RANGE_JOIN = /^\s*:\s*$/;

/**
 * The rectangles a formula references. A reversed range (B9:A1) is put in
 * order, and references joined by the range operator (A1:B2:C3, A1 : B9,
 * S!A1:S!B9) are one rectangle spanning both, as Excel reads them.
 *
 * This counts work (the budget of a recalculation); it is not a reading of
 * what the formula reads: OFFSET, INDIRECT, INDEX and names are not followed.
 * What a formula reads is reads.ts's; build on that, not on this.
 */
export function referenceRects(formula: string, ownSheet: string): RefRect[] {
  const out: RefRect[] = [];
  let previous: { rect: RefRect; end: number } | undefined;
  for (const ref of scanRefs(formula)) {
    const rect: RefRect = {
      sheet: ref.sheet ?? ownSheet,
      r1: Math.min(ref.r1, ref.r2),
      c1: Math.min(ref.c1, ref.c2),
      r2: Math.max(ref.r1, ref.r2),
      c2: Math.max(ref.c1, ref.c2),
    };
    if (ref.kind === 'cols' || ref.kind === 'rows') rect.whole = ref.kind;
    const last = previous?.rect;
    if (
      last &&
      previous &&
      !last.whole &&
      !rect.whole &&
      last.sheet.toLowerCase() === rect.sheet.toLowerCase() &&
      RANGE_JOIN.test(formula.slice(previous.end, ref.start))
    ) {
      last.r1 = Math.min(last.r1, rect.r1);
      last.c1 = Math.min(last.c1, rect.c1);
      last.r2 = Math.max(last.r2, rect.r2);
      last.c2 = Math.max(last.c2, rect.c2);
      previous.end = ref.end;
      continue;
    }
    out.push(rect);
    previous = { rect, end: ref.end };
  }
  return out;
}

/** The used size of a sheet: its last row and column holding a cell. */
export interface SheetExtent {
  rowCount: number;
  colCount: number;
}

const extents = new WeakMap<SheetModel, SheetExtent>();

/**
 * The used size of a sheet, which whole columns and rows reach: the last
 * row and column holding a cell (a row styled further down holds nothing a
 * formula reads).
 */
export function usedExtent(sheet: SheetModel): SheetExtent {
  let extent = extents.get(sheet);
  if (!extent) {
    extent = { rowCount: 0, colCount: 0 };
    for (const cell of cellList(sheet)) {
      if (cell.r > extent.rowCount) extent.rowCount = cell.r;
      if (cell.c > extent.colCount) extent.colCount = cell.c;
    }
    extents.set(sheet, extent);
  }
  return extent;
}

/** A rectangle with whole columns and rows cut at the used size of their sheet; null when nothing is left. */
export function clipRect(
  rect: RefRect,
  sheet: SheetModel | undefined,
): { r1: number; c1: number; r2: number; c2: number } | null {
  const extent = sheet ? usedExtent(sheet) : undefined;
  if (rect.whole === 'cols') {
    const rows = extent?.rowCount ?? 0;
    return rows > 0 ? { r1: 1, c1: rect.c1, r2: rows, c2: rect.c2 } : null;
  }
  if (rect.whole === 'rows') {
    const cols = extent?.colCount ?? 0;
    return cols > 0 ? { r1: rect.r1, c1: 1, r2: rect.r2, c2: cols } : null;
  }
  // a range written out past the data holds nothing to trace there either
  const r2 = Math.min(rect.r2, Math.max(rect.r1, extent?.rowCount ?? rect.r2));
  const c2 = Math.min(rect.c2, Math.max(rect.c1, extent?.colCount ?? rect.c2));
  return { r1: rect.r1, c1: rect.c1, r2, c2 };
}

/** The work the formulas of a workbook make, as counted against the budget. */
export interface FormulaWork {
  /** cells referenced, added over the formulas: a cell two formulas reference counts twice */
  references: number;
  /** at most this many different empty cells are referenced */
  emptyCells: number;
  /** emptyCells + references / REFERENCES_PER_UNIT: what the budget limits */
  work: number;
}

export interface Box {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** Intervals [from, to, from, to, ...] along the lines (rows or columns) of a sheet. */
type Lines = Map<number, number[]>;

/** What the references into one sheet cover, as row intervals and column intervals. */
interface Cover {
  references: number;
  /** rectangles wider than tall, a row interval per row */
  rows: Lines;
  /** rectangles taller than wide, a column interval per column */
  cols: Lines;
}

/** Lines whose intervals are compacted when they reach this many numbers past the last compaction. */
const COMPACT_AFTER = 64;

/** Sorts a line’s intervals and merges the ones that overlap or touch. */
function compact(list: number[]): number[] {
  const pairs: Array<[number, number]> = [];
  for (let i = 0; i < list.length; i += 2) pairs.push([list[i], list[i + 1]]);
  const out: number[] = [];
  for (const [from, to] of pairs.toSorted((x, y) => x[0] - y[0])) {
    const last = out.length - 1;
    if (last > 0 && from <= out[last] + 1) out[last] = Math.max(out[last], to);
    else out.push(from, to);
  }
  return out;
}

function addInterval(lines: Lines, line: number, from: number, to: number): void {
  let list = lines.get(line);
  if (!list) {
    lines.set(line, [from, to]);
    return;
  }
  // the same range referenced again, as most repeated references are
  if (list[list.length - 2] === from && list[list.length - 1] === to) return;
  list.push(from, to);
  if (list.length >= 2 * COMPACT_AFTER) {
    list = compact(list);
    lines.set(line, list);
  }
}

/** Whether a position along a line lies in one of its (compacted) intervals. */
function covered(list: number[] | undefined, at: number): boolean {
  if (!list) return false;
  let lo = 0;
  let hi = list.length / 2 - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (at < list[2 * mid]) hi = mid - 1;
    else if (at > list[2 * mid + 1]) lo = mid + 1;
    else return true;
  }
  return false;
}

/** Compacts every line and returns the positions they cover. */
function coveredArea(lines: Lines): number {
  let area = 0;
  for (const [line, list] of lines) {
    const merged = compact(list);
    lines.set(line, merged);
    for (let i = 0; i < merged.length; i += 2) area += merged[i + 1] - merged[i] + 1;
  }
  return area;
}

/**
 * Adds up references, and what they cover on each sheet. Shared by the
 * count of what a trace follows (here) and of what the calculation engine
 * builds (recalc.ts). A rectangle is kept as intervals along its shorter
 * side, so keeping it costs at most the square root of its area; past
 * `cap` references the total is beyond any budget and no more are kept.
 */
export class WorkTally {
  references = 0;
  private empty = 0;
  private readonly covers = new Map<string, Cover>();

  /** cells of ranges read again (`shareRepeats`): counted at REPEATS_PER_UNIT */
  repeated = 0;
  private readonly boxes = new Set<string>();

  /**
   * `shareRepeats`: a range read again costs time only (the calculation
   * engine keeps one vertex for it); a trace follows it again, so a trace's
   * count leaves this off.
   */
  constructor(
    private readonly cap = FORMULA_WORK_BUDGET * REFERENCES_PER_UNIT,
    private readonly shareRepeats = false,
  ) {}

  /** Whether the count is already beyond any budget, so counting can stop. */
  beyond(): boolean {
    return (
      this.references > this.cap ||
      this.repeated > (this.cap / REFERENCES_PER_UNIT) * REPEATS_PER_UNIT
    );
  }

  /**
   * A referenced rectangle on a sheet (by a key the caller chooses for the
   * sheet). `weight`: what reading it again costs per cell, by the function
   * that reads it, against the costliest measured (READ_COSTS in recalc.ts).
   */
  add(sheetKey: string, box: Box, weight = 1): void {
    const height = box.r2 - box.r1 + 1;
    const width = box.c2 - box.c1 + 1;
    let cost = height * width;
    if (this.shareRepeats && height * width > 1) {
      const id = `${sheetKey}|${box.r1}|${box.c1}|${box.r2}|${box.c2}`;
      if (this.boxes.has(id)) {
        this.repeated += height * width * weight;
        return;
      }
      this.boxes.add(id);
      // the calculation engine builds a range from the one a row shorter, from the same start,
      // when it has it (a running total, SUM($A$1:A9)): the new row and the range's own vertex
      if (height > 1 && this.boxes.has(`${sheetKey}|${box.r1}|${box.c1}|${box.r2 - 1}|${box.c2}`))
        cost = Math.min(cost, width + EXTENDED_RANGE);
    }
    this.references += cost;
    if (this.references > this.cap) return;
    let cover = this.covers.get(sheetKey);
    if (!cover) {
      cover = { references: 0, rows: new Map(), cols: new Map() };
      this.covers.set(sheetKey, cover);
    }
    cover.references += height * width;
    if (height <= width)
      for (let r = box.r1; r <= box.r2; r++) addInterval(cover.rows, r, box.c1, box.c2);
    else for (let c = box.c1; c <= box.c2; c++) addInterval(cover.cols, c, box.r1, box.r2);
  }

  /** Positions read once each, like references (the rows a calculation engine walks). */
  addReads(count: number): void {
    this.references += count;
  }

  /** Empty cells made once each (an array formula's output). */
  addEmpty(count: number): void {
    this.empty += count;
  }

  /**
   * The total. The empty cells referenced on a sheet are at most the
   * references into it, and at most the empty cells its row intervals and
   * its column intervals cover (a cell both cover is counted twice, so this
   * stays an upper bound).
   */
  finish(sheetOf: (sheetKey: string) => SheetModel | undefined): FormulaWork {
    let emptyCells = this.empty;
    for (const [sheetKey, cover] of this.covers) {
      let empty = coveredArea(cover.rows) + coveredArea(cover.cols);
      for (const cell of Object.values(sheetOf(sheetKey)?.cells ?? {})) {
        if (isEmptyCell(cell)) continue;
        if (covered(cover.rows.get(cell.r), cell.c)) empty--;
        if (covered(cover.cols.get(cell.c), cell.r)) empty--;
      }
      emptyCells += Math.min(cover.references, empty);
    }
    return {
      references: this.references,
      emptyCells,
      work: emptyCells + this.references / REFERENCES_PER_UNIT + this.repeated / REPEATS_PER_UNIT,
    };
  }
}

/** A workbook's sheets by lower-case name, as references find them. */
export function sheetsByName(model: WorkbookModel): Map<string, SheetModel> {
  return new Map(model.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet]));
}

const traceWork = new WeakMap<WorkbookModel, FormulaWork>();

/**
 * The work tracing a workbook's formulas makes: the references a trace
 * follows. Counted once per model; a model is not changed after it is read.
 */
export function formulaWork(model: WorkbookModel): FormulaWork {
  const cached = traceWork.get(model);
  if (cached) return cached;
  const sheets = sheetsByName(model);
  const tally = new WorkTally();
  for (const sheet of model.sheets) {
    for (const cell of cellList(sheet)) {
      if (!cell.formula) continue;
      for (const rect of referenceRects(cell.formula, sheet.name)) {
        const sheetKey = rect.sheet.toLowerCase();
        const box = clipRect(rect, sheets.get(sheetKey));
        if (box) tally.add(sheetKey, box);
      }
    }
  }
  const work = tally.finish((sheetKey) => sheets.get(sheetKey));
  traceWork.set(model, work);
  return work;
}

/** Whether the engine skips tracing a workbook: its formulas make more work than the budget. */
export function tracesBeyondBudget(model: WorkbookModel, budget = FORMULA_WORK_BUDGET): boolean {
  return !(formulaWork(model).work <= budget);
}

/**
 * The sentence to show instead of tracing results for these workbooks, or
 * null when they are traced. Every function that follows references returns
 * nothing, without looking, when this is not null: this is how a caller
 * tells "not traced" from "nothing found".
 */
export function traceNotice(...models: WorkbookModel[]): string | null {
  return models.some((model) => tracesBeyondBudget(model)) ? TRACE_SKIPPED : null;
}

/**
 * The formula of the cell a key (`sheet|r|c`, as `positionKey` makes it)
 * names, with the sheet’s own name, if the cell holds one. Read from the
 * end, since a sheet name may hold a "|".
 */
export function formulaAtKey(
  sheets: Map<string, SheetModel>,
  key: string,
): { formula: string; sheet: string } | null {
  const lastBar = key.lastIndexOf('|');
  const rowBar = key.lastIndexOf('|', lastBar - 1);
  const sheet = sheets.get(key.slice(0, rowBar));
  const formula =
    sheet?.cells[`${key.slice(rowBar + 1, lastBar)}:${key.slice(lastBar + 1)}`]?.formula;
  return sheet && formula ? { formula, sheet: sheet.name } : null;
}
