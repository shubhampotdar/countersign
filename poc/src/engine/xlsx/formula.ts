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

const MAX_ROW = 1048576;
const MAX_COL = 16384;

export interface RefToken {
  start: number;
  end: number;
  /** Sheet name (unquoted) if the reference was sheet-qualified. */
  sheet?: string;
  kind: 'cell' | 'range' | 'cols' | 'rows';
  r1: number; c1: number; r2: number; c2: number;
  absR1: boolean; absC1: boolean; absR2: boolean; absC2: boolean;
}

const RE_SHEET_UNQUOTED = /([A-Za-z_À-￿][\w.À-￿]*)!/y;
const RE_CELL = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const RE_CELL2 = /:(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const RE_COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y;
const RE_ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})/y;
const RE_NUMBER = /\d*\.?\d+(?:[eE][+-]?\d+)?/y;
const RE_IDENT = /[A-Za-z_\\$À-￿][\w.$À-￿]*/y;

function isNameChar(ch: string | undefined): boolean {
  return !!ch && /[\w.$À-￿]/.test(ch);
}

function stickyMatch(re: RegExp, s: string, pos: number): RegExpExecArray | null {
  re.lastIndex = pos;
  return re.exec(s);
}

/** Try to parse a reference (without sheet prefix) at position pos. */
function parseRefAt(f: string, pos: number): Omit<RefToken, 'start' | 'sheet'> | null {
  const after = (end: number) => f[end];
  // Row range 1:5
  let m = stickyMatch(RE_ROWS, f, pos);
  if (m && !isNameChar(after(pos + m[0].length)) && after(pos + m[0].length) !== '(') {
    const r1 = +m[2], r2 = +m[4];
    if (r1 >= 1 && r2 >= 1 && r1 <= MAX_ROW && r2 <= MAX_ROW)
      return { end: pos + m[0].length, kind: 'rows', r1, r2, c1: 1, c2: MAX_COL, absR1: !!m[1], absR2: !!m[3], absC1: true, absC2: true };
  }
  // Cell or range
  m = stickyMatch(RE_CELL, f, pos);
  if (m) {
    let end = pos + m[0].length;
    const c1 = lettersToCol(m[2]);
    const r1 = +m[4];
    if (c1 <= MAX_COL && r1 >= 1 && r1 <= MAX_ROW) {
      const m2 = stickyMatch(RE_CELL2, f, end);
      if (m2) {
        const e2 = end + m2[0].length;
        const c2 = lettersToCol(m2[2]);
        const r2 = +m2[4];
        if (!isNameChar(f[e2]) && f[e2] !== '(' && c2 <= MAX_COL && r2 >= 1 && r2 <= MAX_ROW)
          return { end: e2, kind: 'range', r1, c1, r2, c2, absC1: !!m[1], absR1: !!m[3], absC2: !!m2[1], absR2: !!m2[3] };
      }
      if (!isNameChar(f[end]) && f[end] !== '(' && f[end] !== '!')
        return { end, kind: 'cell', r1, c1, r2: r1, c2: c1, absC1: !!m[1], absR1: !!m[3], absC2: !!m[1], absR2: !!m[3] };
    }
  }
  // Column range A:C
  m = stickyMatch(RE_COLS, f, pos);
  if (m && !isNameChar(after(pos + m[0].length)) && after(pos + m[0].length) !== '(') {
    const c1 = lettersToCol(m[2]), c2 = lettersToCol(m[4]);
    if (c1 <= MAX_COL && c2 <= MAX_COL)
      return { end: pos + m[0].length, kind: 'cols', c1, c2, r1: 1, r2: MAX_ROW, absC1: !!m[1], absC2: !!m[3], absR1: true, absR2: true };
  }
  return null;
}

/** Find all cell/range references in a formula (formula text without leading '='). */
export function scanRefs(f: string): RefToken[] {
  const out: RefToken[] = [];
  let i = 0;
  while (i < f.length) {
    const ch = f[i];
    if (ch === '"') {
      // string literal
      i++;
      while (i < f.length) {
        if (f[i] === '"') {
          if (f[i + 1] === '"') { i += 2; continue; }
          break;
        }
        i++;
      }
      i++;
      continue;
    }
    if (ch === '#') {
      // error literal like #REF! or #N/A
      const m = /#[A-Z0-9/]+[!?]?/y; m.lastIndex = i;
      const r = m.exec(f);
      i += r ? r[0].length : 1;
      continue;
    }
    if (ch === "'") {
      // quoted sheet name
      let j = i + 1; let name = '';
      while (j < f.length) {
        if (f[j] === "'") {
          if (f[j + 1] === "'") { name += "'"; j += 2; continue; }
          break;
        }
        name += f[j]; j++;
      }
      if (f[j] === "'" && f[j + 1] === '!') {
        const ref = parseRefAt(f, j + 2);
        if (ref) { out.push({ ...ref, start: i, sheet: name }); i = ref.end; continue; }
      }
      i = j + 1;
      continue;
    }
    const prev = i > 0 ? f[i - 1] : undefined;
    const boundary = !isNameChar(prev) && prev !== "'";
    if (boundary && /[A-Za-z_$\dÀ-￿]/.test(ch)) {
      // sheet-qualified unquoted?
      const ms = stickyMatch(RE_SHEET_UNQUOTED, f, i);
      if (ms) {
        const ref = parseRefAt(f, i + ms[0].length);
        if (ref) { out.push({ ...ref, start: i, sheet: ms[1] }); i = ref.end; continue; }
      }
      const ref = parseRefAt(f, i);
      if (ref) { out.push({ ...ref, start: i }); i = ref.end; continue; }
      if (/\d|\./.test(ch)) {
        const mn = stickyMatch(RE_NUMBER, f, i);
        i += mn ? mn[0].length : 1;
        continue;
      }
      const mi = stickyMatch(RE_IDENT, f, i);
      i += mi ? mi[0].length : 1;
      continue;
    }
    i++;
  }
  return out;
}

function cellText(r: number, c: number, absR: boolean, absC: boolean): string {
  return `${absC ? '$' : ''}${colToLetters(c)}${absR ? '$' : ''}${r}`;
}

export function refText(t: Omit<RefToken, 'start' | 'end'>, sheetName?: string): string {
  const prefix = sheetName !== undefined ? `${quoteSheetName(sheetName)}!` : '';
  switch (t.kind) {
    case 'cell': return prefix + cellText(t.r1, t.c1, t.absR1, t.absC1);
    case 'range': return prefix + cellText(t.r1, t.c1, t.absR1, t.absC1) + ':' + cellText(t.r2, t.c2, t.absR2, t.absC2);
    case 'cols': return `${prefix}${t.absC1 ? '$' : ''}${colToLetters(t.c1)}:${t.absC2 ? '$' : ''}${colToLetters(t.c2)}`;
    case 'rows': return `${prefix}${t.absR1 ? '$' : ''}${t.r1}:${t.absR2 ? '$' : ''}${t.r2}`;
  }
}

/** Replace every reference token using a callback that returns new text (or null to keep). */
export function rewriteRefs(f: string, fn: (t: RefToken) => string | null): string {
  const toks = scanRefs(f);
  if (!toks.length) return f;
  let out = '';
  let pos = 0;
  for (const t of toks) {
    out += f.slice(pos, t.start);
    const rep = fn(t);
    out += rep === null ? f.slice(t.start, t.end) : rep;
    pos = t.end;
  }
  return out + f.slice(pos);
}

/**
 * Maps positions along one axis (rows or columns) from an old layout to a new one.
 * `map[old] = new` (1-based); 0 means the old position was deleted.
 * Positions beyond the mapped range shift by `tailShift`.
 */
export class AxisMap {
  constructor(private readonly map: number[], private readonly tailShift: number) {}

  static identity(): AxisMap { return new AxisMap([], 0); }

  get(old: number): number | null {
    if (old < this.map.length) {
      const v = this.map[old];
      return v > 0 ? v : null;
    }
    return old + this.tailShift;
  }
  /** First surviving position in [a, b], mapped. */
  rangeStart(a: number, b: number): number | null {
    for (let x = a; x <= b; x++) {
      const v = this.get(x);
      if (v !== null) return v;
      if (x >= this.map.length) break;
    }
    return null;
  }
  /** Last surviving position in [a, b], mapped. */
  rangeEnd(a: number, b: number): number | null {
    if (b >= this.map.length) return this.get(b);
    for (let x = b; x >= a; x--) {
      const v = this.get(x);
      if (v !== null) return v;
    }
    return null;
  }
  isIdentity(): boolean {
    if (this.tailShift !== 0) return false;
    for (let i = 1; i < this.map.length; i++) if (this.map[i] !== i) return false;
    return true;
  }
}

export interface SheetTransform {
  /** New sheet name, or null if the sheet no longer exists. */
  newName: string | null;
  rows: AxisMap;
  cols: AxisMap;
}

/**
 * Rewrite a formula's references for a structural change (rows/cols inserted,
 * deleted or moved; sheets renamed or removed), the way Excel would.
 */
export function transformFormula(
  f: string,
  ownSheet: string,
  lookup: (sheetName: string) => SheetTransform | undefined,
): string {
  return rewriteRefs(f, (t) => {
    const target = t.sheet ?? ownSheet;
    const tr = lookup(target) ?? lookupCaseInsensitive(lookup, target);
    if (!tr) return null;
    const prefixName = t.sheet !== undefined ? (tr.newName ?? t.sheet) : undefined;
    if (tr.newName === null) return '#REF!';
    let { r1, r2, c1, c2 } = t;
    if (t.kind === 'cell') {
      const nr = tr.rows.get(r1), nc = tr.cols.get(c1);
      if (nr === null || nc === null) return '#REF!';
      r1 = r2 = nr; c1 = c2 = nc;
    } else {
      if (t.kind !== 'cols') {
        const a = tr.rows.rangeStart(r1, r2), b = tr.rows.rangeEnd(r1, r2);
        if (a === null || b === null) return '#REF!';
        r1 = a; r2 = b;
      }
      if (t.kind !== 'rows') {
        const a = tr.cols.rangeStart(c1, c2), b = tr.cols.rangeEnd(c1, c2);
        if (a === null || b === null) return '#REF!';
        c1 = a; c2 = b;
      }
    }
    return refText({ ...t, r1, r2, c1, c2 }, prefixName);
  });
}

function lookupCaseInsensitive(lookup: (s: string) => SheetTransform | undefined, name: string) {
  return lookup(name.toLowerCase()) ?? lookup(name.toUpperCase());
}

/** Slide relative references by (dr, dc), as Excel does when copying a formula. */
export function shiftFormula(f: string, dr: number, dc: number): string {
  return rewriteRefs(f, (t) => {
    const n = { ...t };
    if (t.kind !== 'cols') {
      if (!t.absR1) n.r1 += dr;
      if (!t.absR2) n.r2 += dr;
    }
    if (t.kind !== 'rows') {
      if (!t.absC1) n.c1 += dc;
      if (!t.absC2) n.c2 += dc;
    }
    if (n.r1 < 1 || n.c1 < 1 || n.r2 < 1 || n.c2 < 1) return '#REF!';
    return refText(n, t.sheet);
  });
}

/** Canonical text for comparing formulas: upper-case and no whitespace outside string literals. */
export function canonicalFormula(f: string): string {
  let out = '';
  let inStr = false;
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (ch === '"') inStr = !inStr;
    if (inStr) out += ch;
    else if (!/\s/.test(ch)) out += ch.toUpperCase();
  }
  return out.startsWith('=') ? out.slice(1) : out;
}

/**
 * Position-independent signature: relative references become offsets (R1C1 style),
 * so the same formula copied down a column has the same signature in every row,
 * and a formula that only moved because rows were inserted above it is unchanged.
 */
/**
 * Formula in relative R1C1 terms (so a formula filled across a row has one
 * signature). `sheetAlias` maps a referenced sheet name to the name it should
 * be compared under (used when that sheet was renamed between versions).
 */
export function relativeSignature(f: string, r: number, c: number, sheetAlias?: (name: string) => string): string {
  const s = rewriteRefs(canonicalFormula(f), (t) => {
    const part = (rr: number, cc: number, aR: boolean, aC: boolean) =>
      `R${aR ? rr : `[${rr - r}]`}C${aC ? cc : `[${cc - c}]`}`;
    const sh = t.sheet ? `${(sheetAlias ? sheetAlias(t.sheet) : t.sheet).toUpperCase()}!` : '';
    if (t.kind === 'cell') return sh + part(t.r1, t.c1, t.absR1, t.absC1);
    if (t.kind === 'cols') return `${sh}C${t.absC1 ? t.c1 : `[${t.c1 - c}]`}:C${t.absC2 ? t.c2 : `[${t.c2 - c}]`}`;
    if (t.kind === 'rows') return `${sh}R${t.absR1 ? t.r1 : `[${t.r1 - r}]`}:R${t.absR2 ? t.r2 : `[${t.r2 - r}]`}`;
    return sh + part(t.r1, t.c1, t.absR1, t.absC1) + ':' + part(t.r2, t.c2, t.absR2, t.absC2);
  });
  return s;
}

/** Formula with every reference replaced by a placeholder (for fuzzy alignment). */
export function shapeSignature(f: string, sheetAlias?: (name: string) => string): string {
  return rewriteRefs(canonicalFormula(f), (t) => (t.sheet ? `${(sheetAlias ? sheetAlias(t.sheet) : t.sheet).toUpperCase()}!¤` : '¤'));
}

/** All (sheet, row, col) cells referenced by a formula, ranges expanded (capped). */
export function referencedCells(f: string, ownSheet: string, cap = 5000): { sheet: string; r: number; c: number }[] {
  const out: { sheet: string; r: number; c: number }[] = [];
  for (const t of scanRefs(f)) {
    if (t.kind === 'cols' || t.kind === 'rows') continue;
    for (let r = t.r1; r <= t.r2; r++)
      for (let c = t.c1; c <= t.c2; c++) {
        out.push({ sheet: t.sheet ?? ownSheet, r, c });
        if (out.length >= cap) return out;
      }
  }
  return out;
}
