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
import { attributesOf, unescapeXml } from '../common/xml';
import { parseRange } from './a1';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';
import { sourceSheetName, type PlanSheet, type SourceSide } from './plan';

/** One table of a side: which columns it covers and each column's definition, as written. */
export interface TableDefinition {
  id?: string;
  name: string;
  c1: number;
  c2: number;
  /** each `tableColumn` element whole, from the first column */
  columns: string[];
}

/**
 * The definition of a column the moved side does not have, at a merged
 * column, for the table (by its id, else its name) that the side moving
 * has: from the side that inserted it, when its own table covers it.
 */
export type ColumnSource = (
  table: { id?: string; name: string },
  mergedCol: number,
) => string | undefined;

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
    if (rel.mode === 'External' || !rel.type?.endsWith('/table')) continue;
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

/**
 * Where a merged sheet's inserted table columns come from, for the side
 * `moving`: a column it has not got takes Main's definition when Main has
 * the column in the same table, else the draft's.
 */
export function columnSource(
  planSheet: PlanSheet,
  tables: Partial<Record<SourceSide, readonly TableDefinition[]>>,
  moving: SourceSide,
): ColumnSource {
  return (wanted, mergedCol) => {
    const origin = planSheet.cols[mergedCol - 1];
    if (!origin || origin[moving] !== undefined) return undefined;
    for (const side of ['main', 'branch'] as const) {
      if (side === moving) continue;
      const at = origin[side];
      if (at === undefined || sourceSheetName(planSheet, side) === undefined) continue;
      const own = tables[side] ?? [];
      const table =
        (wanted.id === undefined ? undefined : own.find((one) => one.id === wanted.id)) ??
        own.find((one) => one.name.toLowerCase() === wanted.name.toLowerCase());
      if (!table || at < table.c1 || at > table.c2) continue;
      const column = table.columns[at - table.c1];
      if (column === undefined || readsCells(column)) return undefined;
      return column;
    }
    return undefined;
  };
}
