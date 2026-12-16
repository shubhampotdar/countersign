/**
 * The columns a side added inside an Excel table, for the writer that moves
 * the other side's table. A column edit inside a table adds or takes away a
 * table column, which Excel names (its header cell's text) and numbers (an
 * id kept through renames), and which can hold a calculated formula, a
 * totals function and a format. When one side inserted a column inside a
 * table, the other side's table gains that side's own definition of it, as
 * Excel wrote it; this module finds it.
 */
import type { Package } from '../common/archive';
import { isInternalTarget } from '../common/relationships';
import { attributesOf, escapeXml, setAttribute, unescapeXml } from '../common/xml';
import { parseRange } from './a1';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import { sourceSheetName, type PlanSheet, type SourceSide } from './plan';
import { renameStructured } from './renames';

/** One table of a side: which columns it covers and each column's definition, as written. */
export interface TableDefinition {
  id?: string;
  name: string;
  c1: number;
  c2: number;
  /** each `tableColumn` element whole, from the first column */
  columns: string[];
}

/** A table as the side moving names it: by its id, else its name. */
export interface TableKey {
  id?: string;
  name: string;
}

/**
 * The columns of a table once its sheet's columns moved, for the side
 * moving: the definition of a column it has not got, from the side that
 * inserted it; and each column the draft added as the merged table names and
 * numbers it, whichever side is moving, so every side moved reads the same.
 */
export interface ColumnSource {
  /** a column the side moving has not got, at a merged column, when the other side's table covers it */
  inserted(table: TableKey, mergedCol: number): string | undefined;
  /** a column the side moving has, at a merged column, as the merged table has it */
  settled(table: TableKey, mergedCol: number, own: string): string;
}

const TABLE_COLUMN = /<(?:\w+:)?tableColumn\b[^>]*?\/>|<((?:\w+:)?tableColumn)\b[\s\S]*?<\/\1>/g;
const TABLE_TAG = /<(?:\w+:)?table\b[^>]*>/;

/** A table part's definition, or null when it has no range. */
export function tableDefinition(xml: string): TableDefinition | null {
  const tag = TABLE_TAG.exec(xml)?.[0];
  if (!tag) return null;
  const table = attributesOf(tag);
  if (!table.ref) return null;
  let range: ReturnType<typeof parseRange>;
  try {
    range = parseRange(table.ref);
  } catch {
    return null;
  }
  const inner = /<((?:\w+:)?tableColumns)\b[^>]*>([\s\S]*?)<\/\1>/.exec(xml)?.[2] ?? '';
  return {
    id: table.id,
    name: unescapeXml(table.displayName ?? table.name ?? ''),
    c1: range.c1,
    c2: range.c2,
    columns: inner.match(TABLE_COLUMN) ?? [],
  };
}

/** The tables on one sheet of a package, by the sheet's part. */
export function tablesOnSheet(
  pkg: Package,
  sheetPath: string,
  maxDepth: number,
): TableDefinition[] {
  const relsXml = pkg.text(relsPathFor(sheetPath));
  if (!relsXml) return [];
  const out: TableDefinition[] = [];
  for (const rel of parseRelationships(relsXml, maxDepth)) {
    if (!isInternalTarget(rel.mode) || !rel.type?.endsWith('/table')) continue;
    const xml = pkg.text(resolveTarget(folderOf(sheetPath), rel.target));
    const table = xml === undefined ? null : tableDefinition(xml);
    if (table) out.push(table);
  }
  return out;
}

/** A calculated or totals formula that names a cell by its address: in another side's places, which a column definition cannot carry. */
function readsCells(column: string): boolean {
  for (const match of column.matchAll(
    /<((?:\w+:)?(?:calculatedColumnFormula|totalsRowFormula))\b[^>]*>([\s\S]*?)<\/\1>/g,
  )) {
    // outside quotes and brackets (structured references), an address
    const bare = unescapeXml(match[2])
      .replace(/"[^"]*"/g, '')
      .replace(/'[^']*'/g, '')
      .replace(/\[[^\]]*\]?/g, '');
    if (/(^|[^\w.])\$?[A-Za-z]{1,3}\$?\d+(?![\w(])/.test(bare)) return true;
  }
  return false;
}

/** A side's table that is the one wanted: by its id, else its name. */
function tableOf(
  tables: readonly TableDefinition[] | undefined,
  wanted: TableKey,
): TableDefinition | undefined {
  const own = tables ?? [];
  return (
    (wanted.id === undefined ? undefined : own.find((one) => one.id === wanted.id)) ??
    own.find((one) => one.name.toLowerCase() === wanted.name.toLowerCase())
  );
}

/** An attribute of a column definition's start tag, as text. */
function attributeOf(column: string, name: string): string | undefined {
  const tag = /^<[^>]*>/.exec(column)?.[0];
  return tag === undefined ? undefined : attributesOf(tag)[name];
}

/** A column definition's name. */
const nameOf = (column: string): string => unescapeXml(attributeOf(column, 'name') ?? '');

/** A column definition with its id and name set, and its formulas naming it by its new name. */
function renamedColumn(
  column: string,
  table: string,
  id: string,
  from: string,
  to: string,
): string {
  const tag = /^<[^>]*>/.exec(column)?.[0] ?? '';
  const retagged =
    setAttribute(setAttribute(tag, 'id', id), 'name', escapeXml(to)) + column.slice(tag.length);
  if (from === to) return retagged;
  const names = new Map([
    [table.toLowerCase(), { name: table, columns: new Map([[from.toLowerCase(), to]]) }],
  ]);
  return retagged.replace(
    /(<((?:\w+:)?(?:calculatedColumnFormula|totalsRowFormula))\b[^>]*>)([\s\S]*?)(<\/\2>)/g,
    (_, open: string, __: string, text: string, close: string) =>
      open + escapeXml(renameStructured(unescapeXml(text), names)) + close,
  );
}

/**
 * Each column the draft added that the merged table names or numbers anew,
 * by merged column: its definition as the merged table has it. One the merge
 * renamed because Main's table has one of its name (`PlanSheet.columnsRenamed`,
 * as renames.ts `addedClashes` names it in the cells) takes that name; one
 * whose id Main's table has takes the next free id, so Main's keeps its own
 * whichever side's table is moved (the twelfth review, minor 9).
 */
function draftAdded(
  planSheet: PlanSheet,
  tables: Partial<Record<SourceSide, readonly TableDefinition[]>>,
  wanted: TableKey,
): Map<number, string> {
  const out = new Map<number, string>();
  const ours = tableOf(tables.main, wanted);
  const theirs = tableOf(tables.branch, wanted);
  if (!theirs) return out;
  const renamed = (planSheet.columnsRenamed ?? []).filter(
    (one) => one.table.toLowerCase() === theirs.name.toLowerCase(),
  );
  const usedIds = new Set((ours?.columns ?? []).map((column) => attributeOf(column, 'id')));
  let next = Math.max(
    0,
    ...[...(ours?.columns ?? []), ...theirs.columns].map(
      (column) => Number(attributeOf(column, 'id')) || 0,
    ),
  );
  const renameAt = new Map(renamed.map((one) => [one.branchCol, one.to]));
  theirs.columns.forEach((column, i) => {
    const branchCol = theirs.c1 + i;
    const mergedCol = planSheet.cols.findIndex((origin) => origin.branch === branchCol) + 1;
    // a column of Main's too is Main's, its id with it
    if (mergedCol < 1 || planSheet.cols[mergedCol - 1].main !== undefined) return;
    let id = attributeOf(column, 'id');
    const to = renameAt.get(branchCol);
    if (to === undefined && (id === undefined || !usedIds.has(id))) return;
    if (id === undefined || usedIds.has(id)) id = String(++next);
    usedIds.add(id);
    out.set(
      mergedCol,
      renamedColumn(column, theirs.name, id, nameOf(column), to ?? nameOf(column)),
    );
  });
  return out;
}

/**
 * Where a merged sheet's table columns come from, for the side `moving`: a
 * column it has not got takes Main's definition when Main has the column in
 * the same table, else the draft's; a column the draft added is as the merged
 * table names and numbers it.
 */
export function columnSource(
  planSheet: PlanSheet,
  tables: Partial<Record<SourceSide, readonly TableDefinition[]>>,
  moving: SourceSide,
): ColumnSource {
  const added = new Map<string, Map<number, string>>();
  const addedOf = (wanted: TableKey): Map<number, string> => {
    const key = `${wanted.id ?? ''}\u0000${wanted.name.toLowerCase()}`;
    let found = added.get(key);
    if (!found) {
      found = draftAdded(planSheet, tables, wanted);
      added.set(key, found);
    }
    return found;
  };
  return {
    inserted(wanted, mergedCol) {
      const origin = planSheet.cols[mergedCol - 1];
      if (!origin || origin[moving] !== undefined) return undefined;
      for (const side of ['main', 'branch'] as const) {
        if (side === moving) continue;
        const at = origin[side];
        if (at === undefined || sourceSheetName(planSheet, side) === undefined) continue;
        const table = tableOf(tables[side], wanted);
        if (!table || at < table.c1 || at > table.c2) continue;
        const column = table.columns[at - table.c1];
        if (column === undefined || readsCells(column)) return undefined;
        return side === 'branch' ? (addedOf(wanted).get(mergedCol) ?? column) : column;
      }
      return undefined;
    },
    settled(wanted, mergedCol, own) {
      return moving === 'branch' ? (addedOf(wanted).get(mergedCol) ?? own) : own;
    },
  };
}
