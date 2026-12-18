/**
 * Excel tables (Insert > Table) as the edit check needs them: each sheet's
 * tables, their range and the name of each column. A table's header cells
 * hold its column names, and formulas refer to columns by those names
 * (Table1[Amount]); Excel keeps the three in step when a header is typed over.
 */
import type { Package } from '../common/archive';
import { isInternalTarget } from '../common/relationships';
import type { Limits } from '../common/limits';
import { attributesOf, unescapeXml } from '../common/xml';
import { parseRange } from './a1';
import { decodeOoxmlText } from './ooxml-text';
import { workbookParts } from './items-read';
import { folderOf, parseRelationships, relsPathFor, resolveTarget } from './package';

export interface TableHeaders {
  name: string;
  /** the table's id in its workbook: Excel keeps it through a rename */
  id?: string;
  /** each column's id, in the order of `columns`: Excel keeps one through its column's rename */
  columnIds: string[];
  /** the header row, or null for a table without one */
  headerRow: number | null;
  firstCol: number;
  /** each column's name, from the first column */
  columns: string[];
  /** the cells the table covers */
  range: { r1: number; c1: number; r2: number; c2: number };
  /** whether its last row is a totals row */
  totalsRow: boolean;
}

/** Each sheet's tables, by sheet name. */
export function tablesOf(pkg: Package, limits: Limits): Map<string, TableHeaders[]> {
  const out = new Map<string, TableHeaders[]>();
  const parts = workbookParts(pkg, limits);
  if (!parts) return out;
  for (const [sheet, path] of parts.sheets) {
    const relsXml = pkg.text(relsPathFor(path));
    if (!relsXml) continue;
    const rels = parseRelationships(relsXml, limits.depth);
    const tables: TableHeaders[] = [];
    for (const rel of rels) {
      if (!rel.type?.endsWith('/table') || !isInternalTarget(rel.mode)) continue;
      const xml = pkg.text(resolveTarget(folderOf(path), rel.target));
      const tag = xml && /<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0];
      if (!xml || !tag) continue;
      const table = attributesOf(tag);
      if (!table.ref) continue;
      const range = parseRange(table.ref);
      const columnTags = [...xml.matchAll(/<(?:\w+:)?tableColumn\b[^>]*>/g)].map((match) =>
        attributesOf(match[0]),
      );
      tables.push({
        name: unescapeXml(table.displayName ?? table.name ?? ''),
        id: table.id,
        columnIds: columnTags.map((column) => column.id ?? ''),
        headerRow: table.headerRowCount === '0' ? null : range.r1,
        firstCol: range.c1,
        totalsRow: !!table.totalsRowCount && table.totalsRowCount !== '0',
        range: { r1: range.r1, c1: range.c1, r2: range.r2, c2: range.c2 },
        // a name holding a line break is stored escaped (_x000A_, ooxml-text.ts): read as it shows
        columns: columnTags.map((column) => decodeOoxmlText(unescapeXml(column.name ?? ''))),
      });
    }
    if (tables.length) out.set(sheet, tables);
  }
  return out;
}

/** The table and column whose header cell is at (r, c), or null. */
export function headerAt(
  tables: TableHeaders[] | undefined,
  r: number,
  c: number,
): { table: string; column: string } | null {
  for (const table of tables ?? []) {
    if (table.headerRow !== r) continue;
    const column = table.columns[c - table.firstCol];
    if (column !== undefined) return { table: table.name, column };
  }
  return null;
}
