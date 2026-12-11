/**
 * Moving what a sheet's other parts store about its rows when the patch
 * writer inserts or deletes rows, as Excel does: Excel tables (their range,
 * filter and sort), notes and threaded comments with the boxes that show
 * them, extended conditional formats and data validation, sparklines, the
 * anchors of embedded objects and form controls, pivot tables placed on the
 * sheet, and the pivot caches the sheet feeds.
 *
 * A range keeps the rows that stay; a note or comment on a deleted row goes
 * with it; a box or object over deleted rows shrinks to the rows left. What
 * cannot be moved this way is refused, with a reason, so the merge goes to
 * the rebuild writer instead: an edit that deletes a table's header row, or
 * every row of a table or of a pivot table's source.
 */
import { must } from '../common/must';
import { escapeXml, setAttribute as setAttributeText } from '../common/xml';
import { XmlText, type Splice, type XmlElement } from '../common/xml-edit';
import { lettersToCol } from './a1';
import type { AxisMap } from './formula';
import { shiftRuleFormula, shiftTableFormulas, type ShiftRefs } from './shift-refs';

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
 * (x14 conditional formats and data validation, sparklines), as offsets into
 * `xml`; null when a formula there holds markup other than text.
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
  const prefix = '<tail>';
  const part = new XmlText(`${prefix}${xml.slice(start, end)}</tail>`, EXTENSION_NAMES, maxDepth);
  const at = (offset: number): number => offset - prefix.length + start;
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
  return local.map((splice) => ({ ...splice, from: at(splice.from), to: at(splice.to) }));
}

// ---------------------------------------------------------------------------
// Anchors of embedded objects and form controls in the sheet

/**
 * The edits that move the anchors of embedded objects and form controls
 * stored in the worksheet (`<oleObjects>`, `<controls>`), as offsets into
 * `xml`: each corner follows its row, a corner on a deleted row moves to the
 * top of the next row left.
 */
export function objectAnchorSplices(xml: string, rows: AxisMap, maxDepth: number): Splice[] {
  const starts = ['<oleObjects', '<controls']
    .map((tag) => xml.indexOf(tag))
    .filter((offset) => offset >= 0);
  if (!starts.length) return [];
  const start = Math.min(...starts);
  // just after the last of the two lists' end tags
  const end = Math.max(
    ...['</oleObjects>', '</controls>'].map((tag) => {
      const at = xml.lastIndexOf(tag);
      return at < 0 ? -1 : at + tag.length;
    }),
  );
  if (end < start) return [];
  const prefix = '<tail>';
  const part = new XmlText(
    `${prefix}${xml.slice(start, end)}</tail>`,
    ['tail', '*:from', '*:to', '*:row', '*:rowOff'],
    maxDepth,
  );
  return cornerSplices(part, rows).map((splice) => ({
    ...splice,
    from: splice.from - prefix.length + start,
    to: splice.to - prefix.length + start,
  }));
}

const DIGITS = /^\d{1,10}$/;

/** Each <from>/<to> corner's row moved: kept rows follow, deleted ones go to the next row left. */
function cornerSplices(part: XmlText, rows: AxisMap): Splice[] {
  const splices: Splice[] = [];
  for (const corner of part.elements) {
    if (!part.matches(corner, '*:from') && !part.matches(corner, '*:to')) continue;
    const row = part.childOf(corner, '*:row');
    const text = row && part.textOf(row);
    if (!row || !text || !DIGITS.test(text)) continue;
    const old = Number(text) + 1;
    const kept = rows.get(old);
    const moved = kept ?? must(rows.rangeStart(old, Number.MAX_SAFE_INTEGER), 'a row survives');
    if (moved !== old) splices.push(textSplice(row, String(moved - 1)));
    const offset = part.childOf(corner, '*:rowOff');
    const offsetText = offset && part.textOf(offset);
    if (kept === null && offset && offsetText && offsetText !== '0')
      splices.push(textSplice(offset, '0'));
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
): { xml: string } | { refusal: string } {
  const moved = shiftTableFormulas(xml, sheet, shift, maxDepth);
  if (moved === null)
    return { refusal: `a formula of a table on “${sheet}” is stored in an unusual form` };
  const part = new XmlText(
    moved,
    ['*:table', '*:autoFilter', '*:sortState', '*:sortCondition'],
    maxDepth,
  );
  const table = part.root();
  if (!table) return { xml: moved };
  const name = part.attribute(table, 'displayName') ?? part.attribute(table, 'name') ?? 'a table';
  const ref = part.attribute(table, 'ref');
  const at = ref === undefined ? null : RANGE_ROWS.exec(ref);
  if (!ref || !at) return { xml: moved };
  const [left, right] = [at[1].replace('$', ''), (at[3] ?? at[1]).replace('$', '')];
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
  const splices: Splice[] = [];
  const set = (element: XmlElement, value: string): void => {
    if (part.attribute(element, 'ref') !== value)
      splices.push(part.setAttribute(element, 'ref', value));
  };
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
    // a sort and its conditions: their rows moved, kept inside the data rows;
    // one over every data row stays over every data row, as rows join the table
    const r1 = Number(rangeAt[2]);
    const r2 = Number(rangeAt[4] ?? rangeAt[2]);
    if (r1 === top + header && r2 === bottom - totals) {
      set(element, `${rangeAt[1]}${first}:${rangeAt[3] ?? rangeAt[1]}${last}`);
      continue;
    }
    const from = Math.min(Math.max(rows.rangeStart(r1, r2) ?? first, first), last);
    const to = Math.max(Math.min(rows.rangeEnd(r1, r2) ?? last, last), from);
    set(element, `${rangeAt[1]}${from}:${rangeAt[3] ?? rangeAt[1]}${to}`);
  }
  return { xml: splices.length ? part.spliced(splices) : moved };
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
export function shiftLegacyDrawing(vml: string, rows: AxisMap): string {
  return vml.replace(SHAPE, (shape) => {
    const note = /ObjectType\s*=\s*"Note"/.test(shape);
    const row = /<x:Row>\s*(\d+)\s*<\/x:Row>/.exec(shape);
    if (note && row && rows.get(Number(row[1]) + 1) === null) return '';
    let out = shape;
    if (row) {
      const kept = rows.get(Number(row[1]) + 1);
      if (kept !== null && kept !== Number(row[1]) + 1)
        out = out.replace(row[0], `<x:Row>${kept - 1}</x:Row>`);
    }
    // LeftColumn, LeftOffset, TopRow, TopOffset, RightColumn, RightOffset, BottomRow, BottomOffset
    out = out.replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (whole, text: string) => {
      const values = text.split(',').map((value) => value.trim());
      if (values.length !== 8 || !values.every((value) => /^\d{1,10}$/.test(value))) return whole;
      for (const [rowAt, offsetAt] of [
        [2, 3],
        [6, 7],
      ]) {
        const old = Number(values[rowAt]) + 1;
        const kept = rows.get(old);
        const moved = kept ?? must(rows.rangeStart(old, Number.MAX_SAFE_INTEGER), 'a row survives');
        values[rowAt] = String(moved - 1);
        if (kept === null) values[offsetAt] = '0';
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
 * why it cannot be.
 */
export function shiftPivotCache(
  xml: string,
  sheet: string,
  shift: ShiftRefs,
  maxDepth: number,
): { xml: string } | { refusal: string } {
  const part = new XmlText(xml, ['*:pivotCacheDefinition', '*:worksheetSource'], maxDepth);
  const root = part.root();
  const splices: Splice[] = [];
  for (const source of part.named('*:worksheetSource')) {
    if (part.attribute(source, 'sheet')?.toLowerCase() !== sheet.toLowerCase()) continue;
    const ref = part.attribute(source, 'ref');
    if (ref === undefined) continue;
    const moved = shift(ref, sheet);
    if (moved.includes(REF))
      return { refusal: `a row edit deletes every row a pivot table reads on “${sheet}”` };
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
): { xml: string } | { refusal: string } {
  const part = new XmlText(xml, ['*:pivotTableDefinition', '*:location'], maxDepth);
  const location = part.named('*:location')[0];
  const ref = location && part.attribute(location, 'ref');
  if (!location || !ref) return { xml };
  const span = /^\$?[A-Z]{1,3}\$?(\d+)(?::\$?[A-Z]{1,3}\$?(\d+))?$/i.exec(ref);
  if (!span) return { refusal: `a pivot table on “${sheet}” is placed in an unusual form` };
  const top = Number(span[1]);
  const bottom = Number(span[2] ?? span[1]);
  const [from, to] = [rows.get(top), rows.get(bottom)];
  if (from === null || to === null || to - from !== bottom - top)
    return { refusal: `a row edit falls inside a pivot table on “${sheet}”` };
  const moved = shift(ref, sheet);
  return { xml: moved === ref ? xml : part.spliced([part.setAttribute(location, 'ref', moved)]) };
}
