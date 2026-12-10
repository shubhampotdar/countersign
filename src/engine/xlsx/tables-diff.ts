/**
 * Tables (Insert > Table) compared between two workbooks, one item each
 * (review 9, item 12): its range, its columns, its name, its header and
 * totals rows. The earlier version's table is first moved into the later
 * one's layout, so a table that only moved with inserted or deleted rows and
 * columns is not a change. Tables are paired by Excel's id, which it keeps
 * through a rename, or else by name.
 */
import type { ItemChange } from '../items';
import { toA1 } from './a1';
import type { Layout } from './items-map';
import type { TableRange, WorkbookModel } from './types';

/** A table where the later version's layout puts it; undefined when its sheet or all its cells are gone. */
function moved(table: TableRange, layout: Layout): TableRange | undefined {
  const to = layout(table.sheet);
  if (!to?.newName) return undefined;
  const r1 = to.rows.rangeStart(table.r1, table.r2);
  const r2 = to.rows.rangeEnd(table.r1, table.r2);
  const c1 = to.cols.rangeStart(table.c1, table.c2);
  const c2 = to.cols.rangeEnd(table.c1, table.c2);
  if (r1 === null || r2 === null || c1 === null || c2 === null) return undefined;
  return { ...table, sheet: to.newName, r1, r2, c1, c2 };
}

const listed = (names: string[]): string =>
  names.length < 2 ? (names[0] ?? '') : `${names.slice(0, -1).join(', ')} and ${names.at(-1)}`;

/** A table in words: "covers A1:C12 on Sales; columns Name and Amt; a header row and a totals row". */
export function tableText(table: TableRange): string {
  const rows = [
    table.headerRows ? 'a header row' : 'no header row',
    table.totalsRows ? 'a totals row' : 'no totals row',
  ];
  return [
    `named ${table.name}`,
    `covers ${toA1(table.r1, table.c1)}:${toA1(table.r2, table.c2)} on ${table.sheet}`,
    `columns ${listed(table.columns ?? [])}`,
    listed(rows),
  ].join('; ');
}

/** One table’s change, where the version that has it puts it. */
const item = (
  table: TableRange,
  was: string | null,
  is: string | null,
  key: string,
): ItemChange<'table'> => ({
  kind: 'table',
  key,
  label: table.name,
  change: was === null ? 'added' : is === null ? 'removed' : 'changed',
  before: was,
  after: is,
  sheet: table.sheet,
  address: `${toA1(table.r1, table.c1)}:${toA1(table.r2, table.c2)}`,
});

const keyOf = (table: TableRange): string =>
  table.id ? `table:id:${table.id}` : `table:${table.name.toLowerCase()}`;

/** The tables added, removed or changed from `a` to `b`, `layout` moving `a`'s into `b`'s rows and columns. */
export function diffTables(
  a: WorkbookModel,
  b: WorkbookModel,
  layout: Layout,
): ItemChange<'table'>[] {
  const after = b.tables ?? [];
  const before = (a.tables ?? []).map((table) => ({ table, there: moved(table, layout) }));
  const byId = new Map<string, number>();
  const byName = new Map<string, number>();
  before.forEach(({ table }, i) => {
    if (table.id) byId.set(table.id, i);
    byName.set(table.name.toLowerCase(), i);
  });
  const used = new Set<number>();
  const out: ItemChange<'table'>[] = [];
  for (const table of after) {
    let i = table.id ? byId.get(table.id) : undefined;
    // a table whose id the earlier one does not share is paired by name only when neither has an id
    if (i === undefined && !(table.id && before.some(({ table: old }) => old.id)))
      i = byName.get(table.name.toLowerCase());
    if (i !== undefined && used.has(i)) i = undefined;
    if (i === undefined) {
      out.push(item(table, null, tableText(table), keyOf(table)));
      continue;
    }
    used.add(i);
    const { table: old, there } = before[i];
    const is = tableText(table);
    // moved with its cells only: the same table; otherwise both said in the later version's rows and columns
    if (!there || tableText(there) !== is)
      out.push(item(table, tableText(there ?? old), is, keyOf(table)));
  }
  before.forEach(({ table }, i) => {
    if (!used.has(i)) out.push(item(table, tableText(table), null, keyOf(table)));
  });
  return out;
}
