/**
 * Formula reference scanning and rewriting.
 *
 * We do not need a full Excel grammar: we need to find every cell/range
 * reference (optionally sheet-qualified) so that we can
 *   - rewrite references when rows/columns are inserted or deleted,
 *   - compare formulas independent of where they sit (relative signature),
 *   - compare formula "shapes" for alignment.
 */
import { colToLetters, lettersToCol, quoteSheetName } from './a1';

/** Excel's sheet size limits. */
const MAX_ROW = 1_048_576;
const MAX_COL = 16_384;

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

type ParsedRef = Omit<RefToken, 'start' | 'sheet'>;

const RE_SHEET_UNQUOTED = /([A-Za-z_À-￿][\w.À-￿]*)!/y;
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
function parseRefAt(formula: string, pos: number): ParsedRef | null {
  return parseRowsAt(formula, pos) ?? parseCellOrRangeAt(formula, pos) ?? parseColsAt(formula, pos);
}

/** The position just after a string literal that opens at `pos` ("" is an escaped quote). */
function skipString(formula: string, pos: number): number {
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
function readQuotedName(formula: string, pos: number): { name: string; close: number } {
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

/** Find all cell/range references in a formula (formula text without leading '='). */
export function scanRefs(formula: string): RefToken[] {
  const out: RefToken[] = [];
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      i = skipString(formula, i);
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
          i = ref.end;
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
      if (ref) {
        out.push({ ...ref, start: i, sheet: unquotedSheet[1] });
        i = ref.end;
        continue;
      }
    }
    const ref = parseRefAt(formula, i);
    if (ref) {
      out.push({ ...ref, start: i });
      i = ref.end;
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

function refText(ref: Omit<RefToken, 'start' | 'end'>, sheetName?: string): string {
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
function rewriteRefs(formula: string, replace: (ref: RefToken) => string | null): string {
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
 * Maps positions along one axis (rows or columns) from an old layout to a new one.
 * `map[old] = new` (1-based); 0 means the old position was deleted.
 * Positions beyond the mapped range shift by `tailShift`.
 */
export class AxisMap {
  constructor(
    private readonly map: number[],
    private readonly tailShift: number,
  ) {}

  static identity(): AxisMap {
    return new AxisMap([], 0);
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

  /** Last surviving position in [a, b], mapped. */
  rangeEnd(a: number, b: number): number | null {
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

type TransformLookup = (sheetName: string) => SheetTransform | undefined;

function lookupAnyCase(lookup: TransformLookup, name: string): SheetTransform | undefined {
  return lookup(name) ?? lookup(name.toLowerCase()) ?? lookup(name.toUpperCase());
}

/** A reference moved by a transform; null when what it pointed at was deleted. */
function transformRef(ref: RefToken, transform: SheetTransform): RefToken | null {
  if (ref.kind === 'cell') {
    const r = transform.rows.get(ref.r1);
    const c = transform.cols.get(ref.c1);
    if (r === null || c === null) return null;
    return { ...ref, r1: r, r2: r, c1: c, c2: c };
  }
  const moved = { ...ref };
  // a range shrinks to the rows and columns that survive
  if (ref.kind !== 'cols') {
    const first = transform.rows.rangeStart(ref.r1, ref.r2);
    const last = transform.rows.rangeEnd(ref.r1, ref.r2);
    if (first === null || last === null) return null;
    moved.r1 = first;
    moved.r2 = last;
  }
  if (ref.kind !== 'rows') {
    const first = transform.cols.rangeStart(ref.c1, ref.c2);
    const last = transform.cols.rangeEnd(ref.c1, ref.c2);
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
  return rewriteRefs(formula, (ref) => {
    const transform = lookupAnyCase(lookup, ref.sheet ?? ownSheet);
    if (!transform) return null;
    if (transform.newName === null) return '#REF!';
    const moved = transformRef(ref, transform);
    if (!moved) return '#REF!';
    return refText(moved, ref.sheet !== undefined ? transform.newName : undefined);
  });
}

/** Canonical text for comparing formulas: upper-case and no whitespace outside string literals. */
export function canonicalFormula(formula: string): string {
  let out = '';
  let inString = false;
  // by UTF-16 unit, as Excel stores the text
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"') inString = !inString;
    if (inString) out += ch;
    else if (!/\s/.test(ch)) out += ch.toUpperCase();
  }
  return out.startsWith('=') ? out.slice(1) : out;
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
 */
export function relativeSignature(
  formula: string,
  r: number,
  c: number,
  sheetAlias?: (name: string) => string,
): string {
  const row = (value: number, absolute: boolean): string =>
    `R${absolute ? value : `[${value - r}]`}`;
  const col = (value: number, absolute: boolean): string =>
    `C${absolute ? value : `[${value - c}]`}`;
  return rewriteRefs(canonicalFormula(formula), (ref) => {
    const prefix = sheetPrefix(ref, sheetAlias);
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
 * How many cells of one formula's ranges are followed when tracing
 * dependencies: more than the ranges of a large model span (a 120-month
 * table of a hundred rows is 12,000 cells), while one runaway range cannot
 * stall a trace.
 */
const MAX_REFERENCED_CELLS = 20_000;

/** All (sheet, row, col) cells referenced by a formula, ranges expanded (capped). */
export function referencedCells(
  formula: string,
  ownSheet: string,
  cap = MAX_REFERENCED_CELLS,
): { sheet: string; r: number; c: number }[] {
  const out: { sheet: string; r: number; c: number }[] = [];
  for (const ref of scanRefs(formula)) {
    if (ref.kind === 'cols' || ref.kind === 'rows') continue;
    for (let r = ref.r1; r <= ref.r2; r++) {
      for (let c = ref.c1; c <= ref.c2; c++) {
        out.push({ sheet: ref.sheet ?? ownSheet, r, c });
        if (out.length >= cap) return out;
      }
    }
  }
  return out;
}
