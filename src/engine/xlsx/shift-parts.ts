/**
 * Moving what a sheet's other parts store about its rows and columns when
 * the patch writer inserts, deletes or moves them, as Excel does: Excel tables (their range,
 * filter and sort), notes and threaded comments with the boxes that show
 * them, extended conditional formats and data validation, sparklines, the
 * anchors of embedded objects and form controls, pivot tables placed on the
 * sheet, and the pivot caches the sheet feeds.
 *
 * A range keeps the rows that stay; a note or comment on a deleted row goes
 * with it; a box or object over deleted rows shrinks to the rows left. What
 * cannot be moved this way is refused, with a reason, so the merge goes to
 * the rebuild writer instead: an edit that deletes a table's header row, or
 * every row of a table or of a pivot table's source; a column edit through a
 * pivot table's output, which Excel itself refuses; and a column inserted
 * inside a table calculated from cells by their addresses. Both sides adding
 * a column of the same name to a table is not refused: the draft's is named
 * as Excel names a second one (table-columns.ts `draftAdded`).
 */
import { must } from '../common/must';
import { escapeXml, setAttribute as setAttributeText, unescapeXml } from '../common/xml';
import { XmlText, type Splice, type XmlElement } from '../common/xml-edit';
import { colToLetters, lettersToCol } from './a1';
import { AxisMap } from './formula';
import { shiftRuleFormula, shiftTableFormulas, type ShiftRefs } from './shift-refs';
import { withTablesBroken } from './renames';
import type { ColumnSource } from './table-columns';

const REF = '#REF!';

/** A space-separated list of ranges shifted; ranges deleted entirely are dropped. */
function shiftList(list: string, sheet: string, shift: ShiftRefs): string {
  return list
    .split(/\s+/)
    .filter(Boolean)
    .map((range) => shift(range, sheet))
    .filter((range) => !range.includes(REF))
    .join(' ');
}

const textSplice = (element: XmlElement, text: string): Splice => ({
  from: element.openEnd,
  to: element.closeStart,
  text: escapeXml(text),
});

const removal = (element: XmlElement): Splice => ({
  from: element.start,
  to: element.end,
  text: '',
});

/** Whether an element is inside one of `elements`. */
function inside(element: XmlElement, elements: Set<XmlElement>): boolean {
  for (let up = element.parent; up; up = up.parent) if (elements.has(up)) return true;
  return false;
}

/** What a slice of a part is wrapped in to be scanned on its own. */
const TAIL_OPEN = '<tail>';

/**
 * Where the character at `index` of `text` starts in its UTF-8 bytes. A part read by
 * XmlText is edited at byte offsets, so a slice of the part's text found by its character index
 * is placed by this: a sheet holding text of more than one byte per character before the slice
 * has more bytes than characters there (the real-file check, r17, F2: every edit of the
 * extension list landed that many bytes early, in the middle of the rule before it).
 */
function byteOffset(text: string, index: number): number {
  return Buffer.byteLength(text.slice(0, index), 'utf8');
}

/**
 * The splices found in a slice of a part, scanned on its own as `<tail>slice</tail>`, placed
 * in the whole part: `start` is the slice's character index in `xml`.
 */
function placedSplices(xml: string, start: number, local: Splice[]): Splice[] {
  const shift = byteOffset(xml, start) - TAIL_OPEN.length;
  return local.map((splice) => ({ ...splice, from: splice.from + shift, to: splice.to + shift }));
}

// ---------------------------------------------------------------------------
// The sheet's extension list

const EXTENSION_NAMES = [
  'tail',
  '*:extLst',
  '*:conditionalFormatting',
  '*:dataValidations',
  '*:dataValidation',
  '*:sparklineGroups',
  '*:sparklineGroup',
  '*:sparklines',
  '*:sparkline',
  '*:sqref',
  '*:f',
];

/** The item an extension's range belongs to, removed when its every range is deleted. */
const ITEMS = ['*:conditionalFormatting', '*:dataValidation', '*:sparkline'];
/** Lists that go when their last item does, and keep a count of what is left. */
const LISTS: Array<[list: string, item: string]> = [
  ['*:dataValidations', '*:dataValidation'],
  ['*:sparklines', '*:sparkline'],
];

/**
 * Where the worksheet's own extension list opens, or -1 when it has none: the
 * list must be the last child, closing just before `end`, and an extLst nested
 * in a rule or inside the list itself is not it.
 */
function ownExtensionList(xml: string, end: number): number {
  if (end < 0 || !/<\/extLst>\s*$/.test(xml.slice(0, end))) return -1;
  let depth = 0;
  const tags = [...xml.slice(0, end).matchAll(/<(\/?)extLst\b/g)];
  for (let k = tags.length - 1; k >= 0; k--) {
    depth += tags[k][1] ? 1 : -1;
    if (depth === 0) return tags[k].index;
  }
  return -1;
}

/**
 * The edits that move the rows stored in a worksheet's extension list
 * (x14 conditional formats and data validation, sparklines), as byte offsets
 * into `xml`'s UTF-8, as XmlText places them; null when a formula there holds
 * markup other than text.
 */
export function extensionSplices(
  xml: string,
  sheet: string,
  shift: ShiftRefs,
  maxDepth: number,
): Splice[] | null {
  const end = xml.lastIndexOf('</');
  const start = ownExtensionList(xml, end);
  if (start < 0) return [];
  const part = new XmlText(
    `${TAIL_OPEN}${xml.slice(start, end)}</tail>`,
    EXTENSION_NAMES,
    maxDepth,
  );
  const local: Splice[] = [];
  const gone = new Set<XmlElement>();
  for (const element of part.named('*:sqref')) {
    const text = part.textOf(element);
    if (text === null) return null;
    const shifted = shiftList(text, sheet, shift);
    if (shifted === text) continue;
    if (shifted) {
      local.push(textSplice(element, shifted));
      continue;
    }
    let item = element.parent;
    while (item && !ITEMS.some((name) => part.matches(must(item, 'an item'), name)))
      item = item.parent;
    if (item) gone.add(item);
  }
  // a list left without items goes too, and so does a sparkline group left without sparklines
  for (const [listName, itemName] of LISTS)
    for (const list of part.named(listName)) {
      const items = part.childrenOf(list, itemName);
      const kept = items.filter((item) => !gone.has(item));
      if (kept.length === items.length) continue;
      if (kept.length) {
        if (part.attribute(list, 'count') !== undefined)
          local.push(part.setAttribute(list, 'count', String(kept.length)));
        continue;
      }
      for (const item of items) gone.delete(item);
      const group = part.matches(list, '*:sparklines') ? list.parent : undefined;
      gone.add(group && part.matches(group, '*:sparklineGroup') ? group : list);
    }
  for (const element of gone) if (!inside(element, gone)) local.push(removal(element));
  for (const element of part.named('*:f')) {
    if (element.empty || inside(element, gone)) continue;
    const text = part.textOf(element);
    if (text === null) return null;
    // the rule's own range list, as it was, for re-basing its formula
    let item = element.parent;
    while (item && !ITEMS.some((name) => part.matches(must(item, 'an item'), name)))
      item = item.parent;
    const sqref = item ? part.childOf(item, '*:sqref') : undefined;
    const shifted = shiftRuleFormula(
      text,
      (sqref && part.textOf(sqref)) ?? undefined,
      sheet,
      shift,
    );
    if (shifted !== text) local.push(textSplice(element, shifted));
  }
  return placedSplices(xml, start, local);
}

// ---------------------------------------------------------------------------
// Anchors of embedded objects and form controls in the sheet

/** The start tag of a list of embedded objects or form controls, in any prefix. */
const OBJECT_LISTS = /<((?:\w+:)?(?:oleObjects|controls))(?=[\s/>])/;

/**
 * The edits that move the anchors of embedded objects and form controls
 * stored in the worksheet (`<oleObjects>`, `<controls>`), as byte offsets into
 * `xml`'s UTF-8: each corner follows its row, a corner on a deleted row moves
 * to the top of the next row left. Each list is read on its own: Excel writes
 * them inside `mc:AlternateContent`, a list in its Choice and maybe another in
 * its Fallback, so what runs from the first list to the last is not balanced
 * XML (the real-file check, r17, F3). Every list's anchors move, a Fallback
 * copy's as its Choice's.
 */
export function objectAnchorSplices(
  xml: string,
  rows: AxisMap,
  maxDepth: number,
  cols: AxisMap = AxisMap.identity(),
): Splice[] {
  const splices: Splice[] = [];
  // the lists come after the cells: no cell's text holds a tag
  const lists = new RegExp(OBJECT_LISTS.source, 'g');
  lists.lastIndex = Math.max(0, xml.lastIndexOf('</sheetData>'));
  for (let open = lists.exec(xml); open; open = lists.exec(xml)) {
    const tagEnd = xml.indexOf('>', open.index);
    if (tagEnd < 0) break;
    // an empty list holds no anchor
    if (xml[tagEnd - 1] === '/') continue;
    const close = `</${open[1]}>`;
    const closeAt = xml.indexOf(close, tagEnd);
    // a list left open: the sheet is not well-formed, which reading it has already refused
    if (closeAt < 0) break;
    const end = closeAt + close.length;
    const part = new XmlText(
      `${TAIL_OPEN}${xml.slice(open.index, end)}</tail>`,
      ['tail', '*:from', '*:to', '*:row', '*:rowOff', '*:col', '*:colOff'],
      maxDepth,
    );
    splices.push(...placedSplices(xml, open.index, cornerSplices(part, rows, cols)));
    lists.lastIndex = end;
  }
  return splices;
}

const DIGITS = /^\d{1,10}$/;

/**
 * Where a corner on line `old` (1-based) goes: a kept line follows, a deleted
 * one goes to the start of the next line left (`reset`: its offset into the
 * line is then 0).
 */
export function movedCorner(old: number, lines: AxisMap): { at: number; reset: boolean } {
  const kept = lines.get(old);
  if (kept !== null) return { at: kept, reset: false };
  return {
    at: must(lines.rangeStart(old, Number.MAX_SAFE_INTEGER), 'a line survives'),
    reset: true,
  };
}

/** Each <from>/<to> corner's row and column moved: kept lines follow, deleted ones go to the next line left. */
function cornerSplices(part: XmlText, rows: AxisMap, cols: AxisMap): Splice[] {
  const splices: Splice[] = [];
  for (const corner of part.elements) {
    if (!part.matches(corner, '*:from') && !part.matches(corner, '*:to')) continue;
    for (const [lineName, offsetName, lines] of [
      ['*:row', '*:rowOff', rows],
      ['*:col', '*:colOff', cols],
    ] as const) {
      const line = part.childOf(corner, lineName);
      const text = line && part.textOf(line);
      if (!line || !text || !DIGITS.test(text)) continue;
      const old = Number(text) + 1;
      const { at, reset } = movedCorner(old, lines);
      if (at !== old) splices.push(textSplice(line, String(at - 1)));
      const offset = part.childOf(corner, offsetName);
      const offsetText = offset && part.textOf(offset);
      if (reset && offset && offsetText && offsetText !== '0')
        splices.push(textSplice(offset, '0'));
    }
  }
  return splices;
}

// ---------------------------------------------------------------------------
// Excel tables

const RANGE_ROWS = /^(\$?[A-Z]{1,3})\$?(\d+)(?::(\$?[A-Z]{1,3})\$?(\d+))?$/i;

/**
 * A table part with its range, filter and sort moved, or why it cannot be.
 * The table is laid out again from its parts, as Excel keeps it: its header
 * row, its data rows (rows inserted among or right under the first of them
 * join it; when every one is deleted, the row below the header becomes its one
 * empty data row) and its totals row, which goes when deleted. Its filter is
 * the table without the totals row, and its sort is kept inside its data rows.
 */
export function shiftTable(
  xml: string,
  sheet: string,
  rows: AxisMap,
  shift: ShiftRefs,
  maxDepth: number,
  cols: AxisMap = AxisMap.identity(),
  /** the columns the other side inserted inside the table, by merged column */
  inserted?: ColumnSource,
): { xml: string } | { refusal: string; change?: string } {
  const moved = shiftTableFormulas(xml, sheet, shift, maxDepth);
  if (moved === null)
    return { refusal: `a formula of a table on “${sheet}” is stored in an unusual form` };
  const part = new XmlText(
    moved,
    [
      '*:table',
      '*:autoFilter',
      '*:filterColumn',
      '*:sortState',
      '*:sortCondition',
      '*:tableColumns',
      '*:tableColumn',
    ],
    maxDepth,
  );
  const table = part.root();
  if (!table) return { xml: moved };
  const name = part.attribute(table, 'displayName') ?? part.attribute(table, 'name') ?? 'a table';
  const ref = part.attribute(table, 'ref');
  const at = ref === undefined ? null : RANGE_ROWS.exec(ref);
  if (!ref || !at) return { xml: moved };
  const [leftAt, rightAt] = [
    lettersToCol(at[1].replace('$', '')),
    lettersToCol((at[3] ?? at[1]).replace('$', '')),
  ];
  const definitions = tableColumnsMoved(part, table, name, sheet, leftAt, rightAt, cols, inserted);
  if ('refusal' in definitions) return definitions;
  const { newLeft, newRight } = definitions;
  /** a column of the table, moved; null when it was deleted */
  const kept = (letters: string): number | null => cols.get(lettersToCol(letters.replace('$', '')));
  const [left, right] = [colToLetters(newLeft), colToLetters(newRight)];
  const top = Number(at[2]);
  const bottom = Number(at[4] ?? at[2]);
  const header = part.attribute(table, 'headerRowCount') === '0' ? 0 : 1;
  const totals = Number(part.attribute(table, 'totalsRowCount') ?? 0) > 0 ? 1 : 0;
  const newHeader = header ? rows.get(top) : null;
  if (header && newHeader === null)
    return { refusal: `a row edit deletes the header row of the table “${name}” on “${sheet}”` };
  const newTotals = totals ? rows.get(bottom) : null;
  const keptTotals = newTotals === null ? 0 : 1;
  const newTop = newHeader ?? rows.rangeStart(top, bottom - totals);
  if (newTop === null)
    return { refusal: `a row edit deletes every row of the table “${name}” on “${sheet}”` };
  // a merge's table over a side's added records reaches the last in its columns (should 3)
  const columns: [number, number] = [lettersToCol(left), lettersToCol(right)];
  let newBottom = newTotals ?? rows.rangeEnd(top, bottom - totals, columns) ?? newTop;
  if (newBottom - newTop + 1 - header - keptTotals < 1) {
    if (keptTotals)
      return {
        refusal: `a row edit deletes every data row of the table “${name}” on “${sheet}”, which has a totals row: Excel keeps one empty data row, which a row edit cannot make`,
      };
    newBottom = newTop + header;
  }
  const first = newTop + header;
  const last = newBottom - keptTotals;
  const splices: Splice[] = [...definitions.splices];
  const set = (element: XmlElement, value: string): void => {
    if (part.attribute(element, 'ref') !== value)
      splices.push(part.setAttribute(element, 'ref', value));
  };
  // the filter's columns, numbered from the table's first: one on a deleted column goes
  for (const filter of part.named('*:filterColumn')) {
    if (!filter.parent || filter.parent.parent !== table) continue;
    const id = Number(part.attribute(filter, 'colId'));
    if (!Number.isInteger(id)) continue;
    const now = cols.get(leftAt + id);
    if (now === null) splices.push({ from: filter.start, to: filter.end, text: '' });
    else if (now - newLeft !== id)
      splices.push(part.setAttribute(filter, 'colId', String(now - newLeft)));
  }
  // the table's own tag in one splice: its range, and its totals row gone
  const tableRef = `${left}${newTop}:${right}${newBottom}`;
  if (tableRef !== ref || (totals && !keptTotals)) {
    const splice = part.setAttribute(table, 'ref', tableRef);
    const trimmed = splice.text.trimEnd();
    splices.push(
      totals && !keptTotals
        ? {
            ...splice,
            text:
              setAttributeText(trimmed, 'totalsRowCount', '0') + splice.text.slice(trimmed.length),
          }
        : splice,
    );
  }
  for (const element of part.elements) {
    if (element === table) continue;
    const range = part.attribute(element, 'ref');
    const rangeAt = range === undefined ? null : RANGE_ROWS.exec(range);
    if (!range || !rangeAt) continue;
    if (part.matches(element, '*:autoFilter')) {
      set(element, `${left}${newTop}:${right}${last}`);
      continue;
    }
    // a sort condition on a deleted column goes; a sort over the table keeps to its columns
    if (part.matches(element, '*:sortCondition') && kept(rangeAt[1]) === null) {
      splices.push({ from: element.start, to: element.end, text: '' });
      continue;
    }
    const c1 = lettersToCol(rangeAt[1].replace('$', ''));
    const c2 = lettersToCol((rangeAt[3] ?? rangeAt[1]).replace('$', ''));
    const [from1, to2] = [cols.rangeStart(c1, c2), cols.rangeEnd(c1, c2)];
    if (from1 === null || to2 === null) {
      splices.push({ from: element.start, to: element.end, text: '' });
      continue;
    }
    // a sort and its conditions: their rows moved, kept inside the data rows;
    // one over every data row stays over every data row, as rows join the table
    const r1 = Number(rangeAt[2]);
    const r2 = Number(rangeAt[4] ?? rangeAt[2]);
    if (r1 === top + header && r2 === bottom - totals) {
      set(element, `${sorted(from1, first)}:${sorted(to2, last)}`);
      continue;
    }
    const from = Math.min(Math.max(rows.rangeStart(r1, r2) ?? first, first), last);
    const to = Math.max(Math.min(rows.rangeEnd(r1, r2) ?? last, last), from);
    set(element, `${sorted(from1, from)}:${sorted(to2, to)}`);
  }
  if (!splices.length) return { xml: moved };
  // a filter left with no filtered column is written empty, as Excel writes it; a sort left with no
  // condition goes
  return {
    xml: part
      .spliced(splices)
      .replace(/<((?:\w+:)?autoFilter)\b([^>]*)>\s*<\/\1>/g, '<$1$2/>')
      .replace(/<((?:\w+:)?sortState)\b[^>]*>\s*<\/\1>/g, ''),
  };
}

/** A cell address from its column and row numbers. */
const sorted = (c: number, r: number): string => `${colToLetters(c)}${r}`;

/**
 * A table's columns once its sheet's columns moved: each kept column's
 * definition in its new place, a deleted one gone (and the table's formulas
 * that name it broken, as Excel breaks them), and each column the other side
 * inserted inside it, or at its edge inside that side's table, as that side
 * defined it, numbered anew when its id is taken. Returns the new edges and
 * the splices of the `tableColumns` element, or why it cannot.
 */
function tableColumnsMoved(
  part: XmlText,
  table: XmlElement,
  name: string,
  sheet: string,
  leftAt: number,
  rightAt: number,
  cols: AxisMap,
  inserted: ColumnSource | undefined,
): { newLeft: number; newRight: number; splices: Splice[] } | { refusal: string; change?: string } {
  const cut = {
    refusal: `a column edit falls inside the table “${name}” on “${sheet}”`,
    change: `inserting or deleting columns inside the table “${name}” on “${sheet}”`,
  };
  const [newLeft, newRight] = [cols.get(leftAt), cols.get(rightAt)];
  const whole = newLeft !== null && newRight !== null && newRight - newLeft === rightAt - leftAt;
  const holder = part.childOf(table, '*:tableColumns');
  const own = holder ? part.childrenOf(holder, '*:tableColumn') : [];
  const wanted = { id: part.attribute(table, 'id'), name };
  const source = (c: number): string | undefined => inserted?.inserted(wanted, c);
  // moved whole, with nothing the other side added at its edges: only its range moves
  if (whole && source(newLeft - 1) === undefined && source(newRight + 1) === undefined)
    return { newLeft, newRight, splices: [] };
  if (!holder || own.length !== rightAt - leftAt + 1) return cut;
  const placed = new Map<number, string>();
  const removed = new Set<string>();
  own.forEach((element, i) => {
    const at = cols.get(leftAt + i);
    if (at === null)
      removed.add(
        `${name.toLowerCase()}[${unescapeXml(part.attribute(element, 'name') ?? '').toLowerCase()}]`,
      );
    else
      placed.set(
        at,
        inserted ? inserted.settled(wanted, at, part.outer(element)) : part.outer(element),
      );
  });
  if (!placed.size)
    return { refusal: `a column edit deletes every column of the table “${name}” on “${sheet}”` };
  let lo = Math.min(...placed.keys());
  let hi = Math.max(...placed.keys());
  const added = new Map<number, string>();
  for (let c = lo + 1; c < hi; c++) {
    if (placed.has(c)) continue;
    const column = source(c);
    if (column === undefined) return cut;
    added.set(c, column);
  }
  for (let column = source(lo - 1); column !== undefined; column = source(lo - 1))
    added.set(--lo, column);
  for (let column = source(hi + 1); column !== undefined; column = source(hi + 1))
    added.set(++hi, column);
  // the kept columns' formulas that name a deleted one break; an added column is numbered anew when
  // its id is taken, and one whose name is taken cannot be added
  const ids = new Set([...placed.values()].map((text) => attributeOf(text, 'id')));
  const names = new Set(
    [...placed.values()].map((text) => (attributeOf(text, 'name') ?? '').toLowerCase()),
  );
  let next = Math.max(0, ...[...ids].map((id) => Number(id) || 0));
  const out: string[] = [];
  for (let c = lo; c <= hi; c++) {
    const kept = placed.get(c);
    if (kept !== undefined) {
      out.push(removed.size ? withFormulasBroken(kept, removed) : kept);
      continue;
    }
    let column = must(added.get(c), 'every column between the edges is placed or added');
    const columnName = unescapeXml(attributeOf(column, 'name') ?? '');
    if (names.has(columnName.toLowerCase()))
      return {
        refusal: `both sides have a column named “${columnName}” in the table “${name}” on “${sheet}”`,
        change: `adding a second column named “${columnName}” to the table “${name}” on “${sheet}”`,
      };
    names.add(columnName.toLowerCase());
    const id = attributeOf(column, 'id');
    if (id === undefined || ids.has(id)) {
      next += 1;
      column = column
        .replace(/^(<[^>]*?)\sid="[^"]*"/, '$1')
        .replace(/^<([\w:]+)/, `<$1 id="${next}"`);
      ids.add(String(next));
    } else {
      ids.add(id);
      next = Math.max(next, Number(id) || 0);
    }
    out.push(column);
  }
  const splices: Splice[] = [{ from: holder.openEnd, to: holder.closeStart, text: out.join('') }];
  if (part.attribute(holder, 'count') !== String(out.length))
    splices.push(part.setAttribute(holder, 'count', String(out.length)));
  return { newLeft: lo, newRight: hi, splices };
}

/** An attribute of an element's start tag, written as XML text. */
function attributeOf(element: string, attribute: string): string | undefined {
  const tag = /^<[^>]*>/.exec(element)?.[0] ?? '';
  return new RegExp(`\\s${attribute}="([^"]*)"`).exec(tag)?.[1];
}

/** A column's calculated and totals formulas with each structured reference to a removed column #REF!. */
function withFormulasBroken(column: string, removed: ReadonlySet<string>): string {
  return column.replace(
    /(<((?:\w+:)?(?:calculatedColumnFormula|totalsRowFormula))\b[^>]*>)([\s\S]*?)(<\/\2>)/g,
    (_, open: string, __: string, text: string, close: string) =>
      open + escapeXml(withTablesBroken(unescapeXml(text), removed)) + close,
  );
}

// ---------------------------------------------------------------------------
// Notes and threaded comments

/** A comments part (notes, or threaded comments) with each moved to its cell's new row; those on deleted rows go. */
export function shiftComments(
  xml: string,
  sheet: string,
  shift: ShiftRefs,
  maxDepth: number,
): string {
  const part = new XmlText(
    xml,
    ['*:comment', '*:threadedComment', '*:commentList', '*:threadedComments'],
    maxDepth,
  );
  const splices: Splice[] = [];
  for (const element of part.elements) {
    if (!part.matches(element, '*:comment') && !part.matches(element, '*:threadedComment'))
      continue;
    const ref = part.attribute(element, 'ref');
    if (ref === undefined) continue;
    const moved = shift(ref, sheet);
    if (moved.includes(REF)) splices.push(removal(element));
    else if (moved !== ref) splices.push(part.setAttribute(element, 'ref', moved));
  }
  return splices.length ? part.spliced(splices) : xml;
}

const SHAPE = /<v:shape\b[\s\S]*?<\/v:shape>/g;

/**
 * A legacy drawing (VML: the boxes of notes, and form controls) with each
 * shape moved: a note's box follows its cell and goes with a deleted row; any
 * shape's anchor rows follow, a corner on a deleted row moving to the next
 * row left.
 */
export function shiftLegacyDrawing(
  vml: string,
  rows: AxisMap,
  cols: AxisMap = AxisMap.identity(),
): string {
  return vml.replace(SHAPE, (shape) => {
    const note = /ObjectType\s*=\s*"Note"/.test(shape);
    const row = /<x:Row>\s*(\d+)\s*<\/x:Row>/.exec(shape);
    const column = /<x:Column>\s*(\d+)\s*<\/x:Column>/.exec(shape);
    if (note && row && rows.get(Number(row[1]) + 1) === null) return '';
    if (note && column && cols.get(Number(column[1]) + 1) === null) return '';
    let out = shape;
    if (row) {
      const kept = rows.get(Number(row[1]) + 1);
      if (kept !== null && kept !== Number(row[1]) + 1)
        out = out.replace(row[0], `<x:Row>${kept - 1}</x:Row>`);
    }
    if (column) {
      const kept = cols.get(Number(column[1]) + 1);
      if (kept !== null && kept !== Number(column[1]) + 1)
        out = out.replace(column[0], `<x:Column>${kept - 1}</x:Column>`);
    }
    // LeftColumn, LeftOffset, TopRow, TopOffset, RightColumn, RightOffset, BottomRow, BottomOffset
    out = out.replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (whole, text: string) => {
      const values = text.split(',').map((value) => value.trim());
      if (values.length !== 8 || !values.every((value) => /^\d{1,10}$/.test(value))) return whole;
      for (const [lineAt, offsetAt, lines] of [
        [0, 1, cols],
        [2, 3, rows],
        [4, 5, cols],
        [6, 7, rows],
      ] as const) {
        const { at, reset } = movedCorner(Number(values[lineAt]) + 1, lines);
        values[lineAt] = String(at - 1);
        if (reset) values[offsetAt] = '0';
      }
      return `<x:Anchor>${values.join(', ')}</x:Anchor>`;
    });
    return out;
  });
}

// ---------------------------------------------------------------------------
// Pivot tables

/**
 * A pivot cache fed by the sheet with its source range moved and set to
 * refresh when the file opens, so the pivot tables show the moved rows; or
 * why it cannot be. A column inserted or deleted inside the source widens or
 * narrows it, its fields kept as last refreshed, as Excel saves it: the
 * refresh on opening makes the new column a field and takes a deleted one's
 * away, as Excel's own refresh does.
 */
export function shiftPivotCache(
  xml: string,
  sheet: string,
  shift: ShiftRefs,
  maxDepth: number,
): { xml: string } | { refusal: string; change?: string } {
  const part = new XmlText(xml, ['*:pivotCacheDefinition', '*:worksheetSource'], maxDepth);
  const root = part.root();
  const splices: Splice[] = [];
  for (const source of part.named('*:worksheetSource')) {
    if (part.attribute(source, 'sheet')?.toLowerCase() !== sheet.toLowerCase()) continue;
    const ref = part.attribute(source, 'ref');
    if (ref === undefined) continue;
    const moved = shift(ref, sheet);
    if (moved.includes(REF))
      return {
        refusal: `a row or column edit deletes every row or column a pivot table reads on “${sheet}”`,
      };
    // a source left with its header row alone keeps one data row, as a table does
    const one = RANGE_ROWS.exec(moved);
    const kept =
      one && Number(one[2]) === Number(one[4] ?? one[2])
        ? `${one[1]}${one[2]}:${one[3] ?? one[1]}${Number(one[2]) + 1}`
        : moved;
    if (kept !== ref) splices.push(part.setAttribute(source, 'ref', kept));
  }
  if (!splices.length || !root) return { xml };
  splices.push(part.setAttribute(root, 'refreshOnLoad', '1'));
  return { xml: part.spliced(splices) };
}

/**
 * A pivot table placed on the sheet, moved with rows inserted or deleted
 * above it; or a refusal for an edit inside it, which Excel does not allow.
 */
export function shiftPivotTable(
  xml: string,
  sheet: string,
  rows: AxisMap,
  shift: ShiftRefs,
  maxDepth: number,
  cols: AxisMap = AxisMap.identity(),
): { xml: string } | { refusal: string; change?: string } {
  const part = new XmlText(xml, ['*:pivotTableDefinition', '*:location'], maxDepth);
  const location = part.named('*:location')[0];
  const ref = location && part.attribute(location, 'ref');
  if (!location || !ref) return { xml };
  const span = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(ref);
  if (!span) return { refusal: `a pivot table on “${sheet}” is placed in an unusual form` };
  const top = Number(span[2]);
  const bottom = Number(span[4] ?? span[2]);
  const [from, to] = [rows.get(top), rows.get(bottom)];
  if (from === null || to === null || to - from !== bottom - top)
    return { refusal: `a row edit falls inside a pivot table on “${sheet}”` };
  const [leftAt, rightAt] = [lettersToCol(span[1]), lettersToCol(span[3] ?? span[1])];
  const [left, right] = [cols.get(leftAt), cols.get(rightAt)];
  if (left === null || right === null || right - left !== rightAt - leftAt)
    return {
      refusal: `a column edit falls inside a pivot table on “${sheet}”`,
      change: `inserting or deleting columns inside a pivot table on “${sheet}”`,
    };
  const moved = shift(ref, sheet);
  return { xml: moved === ref ? xml : part.spliced([part.setAttribute(location, 'ref', moved)]) };
}
