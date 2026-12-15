/**
 * A separate, simple shift of a worksheet part for a row insert or delete:
 * what the untouched-cells test expects the patch writer to write (guard E
 * of the fifth review). It shares no code with the engine: it walks the XML
 * as text, renumbers rows and cells, and moves every A1 reference in a
 * formula and every range attribute by one plain rule. Insert at k: a row
 * r >= k becomes r + 1. Delete k: row k goes, a row r > k becomes r - 1, a
 * reference to row k alone becomes #REF!, a range over it shrinks, and a
 * range left with no rows is removed with the element that held it.
 *
 * It leaves alone what is not the sheet's content: the view (selection,
 * scroll position), which neither Excel's file nor the engine treats as data.
 *
 * Two rules besides, written down here rather than compared away. The
 * engine's own: `<dimension>` (a hint) is A1 to the original's last row and
 * column holding a value or formula, that row moved by the edit. And Excel's:
 * an inserted row takes the formatting of the row above it (its attributes,
 * and an empty cell for each styled cell), or for row 1 the styles of the
 * cells below it.
 *
 * What a text shift cannot know is a value a recalculation changes: it names
 * those cells (`recalculated`), and the test takes their values as written.
 */

export interface RowEdit {
  kind: 'insertRow' | 'deleteRow';
  sheet: string;
  row: number;
}

const unescape = (text: string): string =>
  text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
const escape = (text: string): string =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Row r after the edit; null when deleted. */
export function movedRow(edit: RowEdit, r: number): number | null {
  if (edit.kind === 'insertRow') return r >= edit.row ? r + 1 : r;
  if (r === edit.row) return null;
  return r > edit.row ? r - 1 : r;
}

/** Rows r1..r2 after the edit; null when none is left. */
function movedRows(edit: RowEdit, r1: number, r2: number): [number, number] | null {
  if (edit.kind === 'insertRow')
    return [r1 >= edit.row ? r1 + 1 : r1, r2 >= edit.row ? r2 + 1 : r2];
  if (r1 === edit.row && r2 === edit.row) return null;
  return [r1 > edit.row ? r1 - 1 : r1, r2 >= edit.row ? r2 - 1 : r2];
}

const CELL = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/;

/** "A1", "A1:B5" or "3:7" moved; null when no row of it is left. */
function movedRange(edit: RowEdit, range: string): string | null {
  const [from, to = from] = range.split(':');
  const a = CELL.exec(from);
  const b = CELL.exec(to);
  if (a && b) {
    const rows = movedRows(edit, Number(a[4]), Number(b[4]));
    if (!rows) return null;
    const first = `${a[1]}${a[2]}${a[3]}${rows[0]}`;
    return range.includes(':') ? `${first}:${b[1]}${b[2]}${b[3]}${rows[1]}` : first;
  }
  const rowsOnly = /^(\$?)(\d+):(\$?)(\d+)$/.exec(range);
  if (rowsOnly) {
    const rows = movedRows(edit, Number(rowsOnly[2]), Number(rowsOnly[4]));
    return rows ? `${rowsOnly[1]}${rows[0]}:${rowsOnly[3]}${rows[1]}` : null;
  }
  return range; // whole columns, and anything else, do not move with rows
}

/** A space-separated range list moved; '' when none is left. */
const movedList = (edit: RowEdit, list: string): string =>
  list
    .split(/\s+/)
    .filter(Boolean)
    .map((range) => movedRange(edit, range))
    .filter((range): range is string => range !== null)
    .join(' ');

const sameSheet = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** A formula's references moved, when they are on the edited sheet. */
export function movedFormula(edit: RowEdit, formula: string, ownSheet: string): string {
  let out = '';
  let i = 0;
  let external = false;
  const REF =
    /(?:('(?:[^']|'')+'|[A-Za-z_À-￿][\w.À-￿]*)!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?\d+:\$?\d+|\$?[A-Z]{1,3}:\$?[A-Z]{1,3})(?![\w(!.])/y;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      const end = formula.indexOf('"', i + 1);
      let stop = end < 0 ? formula.length : end + 1;
      while (formula[stop] === '"') stop = formula.indexOf('"', stop + 1) + 1 || formula.length;
      out += formula.slice(i, stop);
      i = stop;
      continue;
    }
    if (ch === '[') {
      let depth = 0;
      let j = i;
      for (; j < formula.length; j++) {
        if (formula[j] === '[') depth++;
        else if (formula[j] === ']' && --depth === 0) break;
      }
      out += formula.slice(i, j + 1);
      external = /^\[\d+\]$/.test(formula.slice(i, j + 1));
      i = j + 1;
      continue;
    }
    const before = formula[i - 1] ?? '';
    REF.lastIndex = i;
    const match = /[\w.$]/.test(before) && !external ? null : REF.exec(formula);
    if (match) {
      const sheet = match[1] ? match[1].replace(/^'|'$/g, '').replace(/''/g, "'") : ownSheet;
      if (!external && sameSheet(sheet, edit.sheet)) {
        const moved = movedRange(edit, match[2]);
        out += `${match[1] ? `${match[1]}!` : ''}${moved ?? '#REF!'}`;
      } else out += match[0];
      external = false;
      i += match[0].length;
      continue;
    }
    if (!/[\w.]/.test(ch)) external = false;
    out += ch;
    i++;
  }
  return out;
}

/** Elements whose text is a formula. */
const FORMULA_TEXT = /<((?:\w+:)?(?:f|formula|formula1|formula2))\b([^>]*)>([^<]*)<\/\1>/g;
/** Elements removed with their last range, and the list that counts them. */
const RANGED = [
  'mergeCell',
  'dataValidation',
  'hyperlink',
  'conditionalFormatting',
  'x14:conditionalFormatting',
  'x14:dataValidation',
  'protectedRange',
  'ignoredError',
];

/** The worksheet part of `sheetName` after `edit`, by the simple rule. */
export function shiftedSheet(xml: string, sheetName: string, edit: RowEdit): string {
  const own = sameSheet(sheetName, edit.sheet);
  // a colour scale's, data bar's or icon set's threshold given as a reference or formula
  const thresholds = (text: string) =>
    text.replace(
      /(<(?:\w+:)?cfvo\b[^>]*\bval=")([^"]*[A-Za-z][^"]*)"/g,
      (_m, open: string, value: string) =>
        `${open}${escape(movedFormula(edit, unescape(value), sheetName)).replace(/"/g, '&quot;')}"`,
    );
  const formulas = (text: string) =>
    thresholds(text).replace(FORMULA_TEXT, (_, name: string, attributes: string, body: string) => {
      const moved = escape(movedFormula(edit, unescape(body), sheetName));
      return `<${name}${own ? attributes.replace(/\b(ref|r1|r2)="([^"]*)"/g, (_all, key, value) => `${key}="${movedList(edit, value)}"`) : attributes}>${moved}</${name}>`;
    });
  if (!own) return formulas(xml);
  const start = xml.indexOf('<sheetData');
  const end = xml.indexOf('</sheetData>');
  // a frozen pane: a row inserted or deleted among the frozen rows freezes one more or fewer
  const head = xml.slice(0, start).replace(/<pane\b[^>]*>/g, (pane) => {
    const y = Number(/\sySplit="(\d+)"/.exec(pane)?.[1] ?? 0);
    if (!/\sstate="frozen(?:Split)?"/.test(pane) || !y || edit.row > y) return pane;
    const delta = edit.kind === 'insertRow' ? 1 : -1;
    if (y + delta < 1) return pane;
    return pane
      .replace(/(\sySplit=")\d+"/, `$1${y + delta}"`)
      .replace(
        /(\stopLeftCell="[A-Z]+)(\d+)"/,
        (_m, open: string, row: string) =>
          `${open}${Math.max(Number(row) + delta, y + delta + 1)}"`,
      );
  });
  const data = rerooted(start < 0 || end < 0 ? xml.slice(start) : xml.slice(start, end), edit);
  const tail = end < 0 ? '' : xml.slice(end);
  // rows and cells
  const moved = data.replace(
    /<row\b([^>]*?)\br="(\d+)"([^>]*?)(\/>|>[\s\S]*?<\/row>)/g,
    (_, pre: string, r: string, post: string, body: string) => {
      const to = movedRow(edit, Number(r));
      if (to === null) return '';
      const cells = body.replace(
        /(<c\b[^>]*?\br=")([A-Z]+)(\d+)"/g,
        (__, open, col) => `${open}${col}${to}"`,
      );
      return `<row${pre}r="${to}"${post}${cells}`;
    },
  );
  const rows = edit.kind === 'insertRow' ? withInsertedRow(moved, edit.row) : moved;
  // ranges after the cells: moved, and an element left with none removed
  let after = tail.replace(
    /<(\w+:)?sqref>([^<]*)<\/\1?sqref>/g,
    (_all, prefix = '', list: string) =>
      `<${prefix}sqref>${movedList(edit, list)}</${prefix}sqref>`,
  );
  after = after.replace(
    /(<(?!sheetView|selection|pane)[\w:]+\b[^>]*?\b(?:sqref|ref)=")([^"]*)"/g,
    (_, open: string, list: string) => `${open}${movedList(edit, list)}"`,
  );
  for (const name of RANGED) {
    const empty = new RegExp(
      `<${name}\\b[^>]*?\\b(?:sqref|ref)=""[^>]*?(?:/>|>[\\s\\S]*?</${name}>)`,
      'g',
    );
    after = after.replace(empty, '');
    const emptyChild = new RegExp(
      `<${name}\\b(?:(?!</${name}>)[\\s\\S])*?<(\\w+:)?sqref></\\1?sqref></${name}>`,
      'g',
    );
    after = after.replace(emptyChild, '');
  }
  // an embedded object's or a form control's corners (rows counted from 0): a kept row follows the
  // edit; a corner in the deleted row stays at its number, the row that took its place, at its top
  after = after.replace(/<(oleObjects|controls)\b[\s\S]*?<\/\1>/g, (list) =>
    list.replace(
      /<((?:\w+:)?)(from|to)>([\s\S]*?)<\/\1\2>/g,
      (corner: string, prefix: string, which: string, body: string) => {
        const row = /<((?:\w+:)?)row>(\d+)<\/\1row>/.exec(body);
        if (!row) return corner;
        const landed = movedRow(edit, Number(row[2]) + 1);
        const inner = body.replace(
          row[0],
          `<${row[1]}row>${(landed ?? Number(row[2]) + 1) - 1}</${row[1]}row>`,
        );
        const topped =
          landed === null
            ? inner.replace(/<((?:\w+:)?)rowOff>\d+<\/\1rowOff>/, '<$1rowOff>0</$1rowOff>')
            : inner;
        return `<${prefix}${which}>${topped}</${prefix}${which}>`;
      },
    ),
  );
  // a list left empty goes, and a list's count is what it holds
  after = after.replace(
    /<(mergeCells|dataValidations|hyperlinks|protectedRanges|ignoredErrors)\b([^>]*)>([\s\S]*?)<\/\1>/g,
    (_all, list: string, attributes: string, body: string) => {
      const items = (body.match(new RegExp(`<${list.slice(0, -1)}\\b`, 'g')) ?? []).length;
      if (!items) return '';
      return `<${list}${attributes.replace(/\bcount="\d+"/, `count="${items}"`)}>${body}</${list}>`;
    },
  );
  // a sheet left with no rows is written as Excel writes it
  if (/^<sheetData\b[^>]*>$/.test(rows) && after.startsWith('</sheetData>'))
    return formulas(
      withDimension(head, data, edit) +
        rows.replace(/>$/, '/>') +
        after.slice('</sheetData>'.length),
    );
  return formulas(withDimension(head, data, edit) + rows + after);
}

/** The head of a sheet with its dimension from A1 to the used range of the original `rows`, its last row moved (kept when none is left). */
function withDimension(head: string, rows: string, edit: RowEdit): string {
  let lastRow = 0;
  let lastCol = 0;
  for (const cell of rows.matchAll(
    /<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*?(?:\/>|>([\s\S]*?)<\/c>)/g,
  )) {
    if (!/<(?:v|f|is)\b/.test(cell[3] ?? '')) continue;
    let col = 0;
    for (const letter of cell[1]) col = col * 26 + letter.charCodeAt(0) - 64;
    lastRow = Math.max(lastRow, Number(cell[2]));
    lastCol = Math.max(lastCol, col);
  }
  lastRow += lastRow >= edit.row ? (edit.kind === 'insertRow' ? 1 : -1) : 0;
  if (lastRow < 1) return head;
  let letters = '';
  for (let n = lastCol; n > 0; n = Math.floor((n - 1) / 26))
    letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return head.replace(/(<dimension\b[^>]*\bref=")[^"]*"/, `$1A1:${letters}${lastRow}"`);
}

/** Row `k`, inserted into rows already moved: formatted as its neighbour. */
function withInsertedRow(rows: string, k: number): string {
  const ROW = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
  const all = [...rows.matchAll(ROW)].map((match) => ({
    match,
    r: Number(/\br="(\d+)"/.exec(match[1])?.[1]),
  }));
  const source = all.find((row) => row.r === (k === 1 ? 2 : k - 1));
  if (!source) return rows;
  const styled = [
    ...(source.match[3] ?? '').matchAll(/<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?\bs="(\d+)"/g),
  ]
    .map((cell) => `<c r="${cell[1]}${k}" s="${cell[2]}"/>`)
    .join('');
  if (k === 1 && !styled) return rows;
  const attributes = k === 1 ? ' r="1"' : source.match[1].replace(/\br="\d+"/, `r="${k}"`);
  const inserted = styled ? `<row${attributes}>${styled}</row>` : `<row${attributes}/>`;
  const next = all.find((row) => row.r > k);
  if (!next) return rows.replace(/$/, inserted);
  const at = next.match.index ?? 0;
  return rows.slice(0, at) + inserted + rows.slice(at);
}

const POSITIONAL = /(?<![\w.])(?:ROW|ROWS|COLUMN|COLUMNS|OFFSET|INDIRECT|CELL|ADDRESS)\s*\(/i;

/** An Excel table: its name and the rows its part's `ref` spans, on its sheet. */
export interface TableRows {
  name: string;
  sheet: string;
  r1: number;
  r2: number;
}

/**
 * Whether a formula reads a column of a table (`Sales[Amt]`; not only its
 * own row, `[@Amt]` or `[[#This Row],…]`) the edit resizes: a row inserted or
 * deleted below its header and within it. A table the edit only moves (a row
 * above it) reads what it read.
 */
function readsResizedTable(text: string, edit: RowEdit, tables: readonly TableRows[]): boolean {
  return tables.some(
    (table) =>
      sameSheet(table.sheet, edit.sheet) &&
      edit.row > table.r1 &&
      edit.row <= table.r2 &&
      new RegExp(
        `(?<![\\w.\\\\])${table.name.replace(/[.\\\\]/g, '\\$&')}\\[(?!@|\\[?#This Row\\])`,
        'i',
      ).test(text),
  );
}

/**
 * The cells (sheet!A1, after the edit) whose value the edit may change
 * without a change of their inputs: a formula on the edited sheet, or naming
 * it, that uses a position function, reads a range of it the edit resized or
 * reads a row the edit deleted (now #REF!); a formula anywhere naming a table
 * the edit resizes (`tables`); and, on the same sheet, a formula reading one
 * of those, and so on.
 */
export function recalculated(
  xml: string,
  sheetName: string,
  edit: RowEdit,
  tables: readonly TableRows[] = [],
): Set<string> {
  const out = new Set<string>();
  const own = sameSheet(sheetName, edit.sheet);
  const groups = sharedGroups(xml);
  const formulas: Array<{ at: string; text: string }> = [];
  for (const cell of xml.matchAll(/<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*>([\s\S]*?)<\/c>/g)) {
    const formula = /<f\b[^>]*>([^<]*)<\/f>/.exec(cell[3])?.[1];
    const si = /<f\b[^>]*\bt="shared"[^>]*\bsi="(\d+)"/.exec(cell[3])?.[1];
    const group = si === undefined ? undefined : groups.get(si);
    const text =
      formula !== undefined
        ? unescape(formula)
        : group
          ? offsetFormula(group.text, Number(cell[2]) - group.r, colNumber(cell[1]) - group.c)
          : undefined;
    if (text === undefined) continue;
    const r = own ? movedRow(edit, Number(cell[2])) : Number(cell[2]);
    if (r === null) continue;
    formulas.push({ at: `${cell[1]}${r}`, text: own ? movedFormula(edit, text, sheetName) : text });
    if (readsResizedTable(text, edit, tables)) {
      out.add(`${sheetName}!${cell[1]}${r}`);
      continue;
    }
    const names = own || text.toLowerCase().includes(`${edit.sheet.toLowerCase()}!`);
    if (!names) continue;
    const lost =
      !text.toUpperCase().includes('#REF!') &&
      movedFormula(edit, text, sheetName).toUpperCase().includes('#REF!');
    if (POSITIONAL.test(text) || resizes(edit, text, sheetName) || lost)
      out.add(`${sheetName}!${cell[1]}${r}`);
  }
  for (let grown = true; grown;) {
    grown = false;
    for (const { at, text } of formulas) {
      const key = `${sheetName}!${at}`;
      if (out.has(key) || !readsAny(text, sheetName, out)) continue;
      out.add(key);
      grown = true;
    }
  }
  return out;
}

/** Whether a formula reads, on its own sheet, one of the cells named (sheet!A1). */
function readsAny(formula: string, ownSheet: string, names: ReadonlySet<string>): boolean {
  const cells = [...names].map((name) => {
    const [, col, row] = /!([A-Z]+)(\d+)$/.exec(name) ?? [];
    return { c: colNumber(col ?? 'A'), r: Number(row) };
  });
  const REF =
    /(?:('(?:[^']|'')+'|[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![\w(!])/g;
  for (const part of formula.split('"').filter((_, i) => i % 2 === 0))
    for (const match of part.matchAll(REF)) {
      const sheet = match[1]?.replace(/^'|'$/g, '').replace(/''/g, "'");
      if (sheet !== undefined && !sameSheet(sheet, ownSheet)) continue;
      const c1 = colNumber(match[2]);
      const r1 = Number(match[3]);
      const c2 = match[4] ? colNumber(match[4]) : c1;
      const r2 = match[5] ? Number(match[5]) : r1;
      if (cells.some(({ c, r }) => c >= c1 && c <= c2 && r >= r1 && r <= r2)) return true;
    }
  return false;
}

/** Whether a formula reads a range of the edited sheet that the edit makes longer or shorter. */
function resizes(edit: RowEdit, formula: string, ownSheet: string): boolean {
  const REF =
    /(?:('(?:[^']|'')+'|[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*)!)?\$?[A-Z]{1,3}\$?(\d+):\$?[A-Z]{1,3}\$?(\d+)|(?:('(?:[^']|'')+'|[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*)!)?\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![\w(])/g;
  for (const match of formula.replace(/"(?:[^"]|"")*"/g, '').matchAll(REF)) {
    const quoted = match[1] ?? match[4];
    const sheet = quoted ? quoted.replace(/^'|'$/g, '').replace(/''/g, "'") : ownSheet;
    if (!sameSheet(sheet, edit.sheet)) continue;
    if (match[2] === undefined) return true; // a whole column: what is at each row moved
    const r1 = Number(match[2]);
    const r2 = Number(match[3]);
    if (
      edit.kind === 'insertRow' ? edit.row > r1 && edit.row <= r2 : edit.row >= r1 && edit.row <= r2
    )
      return true;
  }
  return false;
}

const cellAt = (xml: string, address: string) =>
  new RegExp(`<c\\b[^>]*?\\br="${address}"[^>]*?(?:/>|>[\\s\\S]*?</c>)`).exec(xml);

/** A cell element's value: its `t` attribute and its `<v>`. */
const valueOf = (cell: string) => ({
  t: /\st="[^"]*"/.exec(cell.slice(0, cell.indexOf('>')))?.[0] ?? '',
  v: /<v>[^<]*<\/v>|<v\/>/.exec(cell)?.[0] ?? '',
});

/** `expected` with the value (its `t` and `<v>`) of each named cell as `written` has it. */
export function withValuesOf(
  expected: string,
  written: string,
  names: ReadonlySet<string>,
  sheetName: string,
): string {
  if (!names.size) return expected;
  let out = expected;
  for (const name of names) {
    const address = name.slice(sheetName.length + 1);
    const want = cellAt(out, address);
    const got = cellAt(written, address);
    if (!want || !got) continue;
    const from = valueOf(want[0]);
    const to = valueOf(got[0]);
    let cell = want[0];
    const open = cell.slice(0, cell.indexOf('>') + 1);
    const tagged = from.t
      ? open.replace(from.t, to.t)
      : open.replace(/\s*\/?>$/, (end) => `${to.t}${end}`);
    cell = tagged + cell.slice(open.length);
    cell = from.v ? cell.replace(from.v, to.v) : cell.replace('</c>', `${to.v}</c>`);
    out = out.slice(0, want.index) + cell + out.slice(want.index + want[0].length);
  }
  return out;
}

const colNumber = (letters: string): number =>
  [...letters].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0);
const colLetters = (n: number): string => {
  let out = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  return out;
};

/** Each shared group's first cell (row, column) and formula, by si. */
function sharedGroups(xml: string): Map<string, { r: number; c: number; text: string }> {
  const out = new Map<string, { r: number; c: number; text: string }>();
  for (const cell of xml.matchAll(
    /<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*>(?:(?!<\/c>)[\s\S])*?<f\b([^>]*\bt="shared"[^>]*\bref="[^"]*"[^>]*)>([^<]*)<\/f>/g,
  )) {
    const si = /\bsi="(\d+)"/.exec(cell[3])?.[1];
    if (si !== undefined)
      out.set(si, { r: Number(cell[2]), c: colNumber(cell[1]), text: unescape(cell[4]) });
  }
  return out;
}

/** A formula as it reads `dr` rows and `dc` columns away: its relative references moved. */
export function offsetFormula(formula: string, dr: number, dc: number): string {
  return formula
    .split('"')
    .map((part, i) =>
      i % 2
        ? part
        : part.replace(
            /(?<![\w.$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(!.])/g,
            (_m, absC: string, col: string, absR: string, row: string) =>
              `${absC}${absC ? col : colLetters(colNumber(col) + dc)}${absR}${absR ? row : Number(row) + dr}`,
          ),
    )
    .join('"');
}

/**
 * A shared group whose first cell is on the deleted row: its next cell holds
 * the group's formula from now on (as Excel writes it), its range as before
 * (moved with the rest).
 */
function rerooted(data: string, edit: RowEdit): string {
  if (edit.kind !== 'deleteRow') return data;
  let out = data;
  for (const [si, group] of sharedGroups(data)) {
    if (group.r !== edit.row) continue;
    const ref = new RegExp(`<f\\b[^>]*\\bt="shared"[^>]*\\bref="([^"]*)"[^>]*\\bsi="${si}"`).exec(
      out,
    )?.[1];
    const member = new RegExp(
      `<c\\b[^>]*?\\br="([A-Z]+)(\\d+)"[^>]*>(?:(?!</c>)[\\s\\S])*?(<f\\b[^>]*\\bt="shared"[^>]*\\bsi="${si}"[^>]*/>)`,
      'g',
    );
    for (const match of out.matchAll(member)) {
      if (Number(match[2]) === edit.row) continue;
      const text = offsetFormula(
        group.text,
        Number(match[2]) - group.r,
        colNumber(match[1]) - group.c,
      );
      const master = `<f t="shared" ref="${ref}" si="${si}">${escape(text)}</f>`;
      const at = (match.index ?? 0) + match[0].length - match[3].length;
      out = out.slice(0, at) + master + out.slice(at + match[3].length);
      break;
    }
  }
  return out;
}
