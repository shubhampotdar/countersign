/**
 * Names merged three ways that collide (the fifteenth review, should 4).
 * Each side may rename a table or its columns, or add a defined name, and
 * each such change is taken from the side that made it; two of them can
 * then give one name to two things Excel requires to be named apart:
 *
 * - two columns of one table (Main renames Qty to Amount, the draft Amt to
 *   amount: Excel compares column names without case);
 * - a table and a defined name, or two tables (Main adds the name Sales, the
 *   draft renames its table to Sales): a workbook's table and defined names
 *   are one set, compared without case.
 *
 * Each collision is a conflict naming both. The side whose name gives way
 * has that change undone before the merge reads it, as the decided readings
 * of rows are (merge.ts readingsDecided): its rename taken back (the table's
 * name or column's, its header cell, and its own formulas' structured
 * references) or the defined name it added left out. The writer sets the
 * name back in the table's part too (`MergePlan.namesKept`).
 */
import type { ConflictLog } from '../common/conflicts';
import type { MergeConflict } from '../types';
import { renameStructured } from './renames';
import { encodeOoxmlText } from './ooxml-text';
import type { DefinedNameModel, TableRange, WorkbookModel } from './types';

type Side = 'main' | 'branch';

/** A table name, or a column's, the writer sets back to the starting point's in the table's part. */
export interface NameKept {
  /** the table: its id, and its name at the starting point */
  tableId?: string;
  table: string;
  /** the column, when it is a column's name: its id and its name at the starting point */
  columnId?: string;
  column?: string;
}

/** What one side gives way on. */
interface Undo {
  side: Side;
  /** a table's own name, or one of its columns (by its place), back to the starting point's */
  table?: { base: TableRange; column?: number };
  /** a defined name the side added, left out */
  name?: string;
}

const lower = (text: string) => text.toLowerCase();

/** Each starting point's table and the side's table it is: by id, else by name. */
function pairedTables(
  base: readonly TableRange[],
  side: readonly TableRange[],
): Map<TableRange, TableRange> {
  const out = new Map<TableRange, TableRange>();
  for (const table of base) {
    const found =
      (table.id !== undefined && side.find((one) => one.id === table.id)) ||
      side.find((one) => lower(one.name) === lower(table.name));
    if (found) out.set(table, found);
  }
  return out;
}

/** The workbook-wide names a side added (not the starting point's), as written. */
function addedNames(base: WorkbookModel, side: WorkbookModel): string[] {
  const had = new Set((base.names ?? []).map((name) => lower(name.name)));
  return (side.names ?? [])
    .filter((name) => !name.name.startsWith('_xlnm.') && !had.has(lower(name.name)))
    .map((name) => name.name);
}

function clashConflict(
  key: string,
  what: string,
  texts: { main: string; branch: string },
  base: string,
): MergeConflict {
  return {
    id: `item|name|${key}`,
    kind: 'item',
    sheet: '',
    location: `name|${key}`,
    label: what,
    description: `Both sides gave the name “${texts.main}” to different things: ${what}. Excel needs them named apart.`,
    base: { exists: true, text: base },
    main: { exists: true, text: texts.main },
    branch: { exists: true, text: texts.branch },
    options: [
      { key: 'main', label: `Keep Main’s: ${texts.main}` },
      { key: 'branch', label: `Keep the draft’s: ${texts.branch}` },
    ],
    allowCustom: false,
  };
}

/**
 * The collisions between the two sides' names, each decided (Main's by
 * default), and the versions with the losing side's change undone.
 */
export function nameClashes(
  base: WorkbookModel,
  main: WorkbookModel,
  branch: WorkbookModel,
  log: ConflictLog,
): { main: WorkbookModel; branch: WorkbookModel; kept: NameKept[] } {
  const undos: Undo[] = [];
  const baseTables = base.tables ?? [];
  const ours = pairedTables(baseTables, main.tables ?? []);
  const theirs = pairedTables(baseTables, branch.tables ?? []);
  const decide = (conflict: MergeConflict, ifDraft: Undo, ifMain: Undo) =>
    undos.push(log.decide(conflict, 'main') === 'main' ? ifMain : ifDraft);

  // two columns of one table given one name, one by each side's rename
  for (const table of baseTables) {
    const [m, d] = [ours.get(table), theirs.get(table)];
    const columns = table.columns ?? [];
    if (!m?.columns || !d?.columns || m.columns.length !== columns.length) continue;
    if (d.columns.length !== columns.length) continue;
    const renamedBy = (i: number): Side | undefined =>
      lower(m.columns?.[i] ?? '') !== lower(columns[i])
        ? 'main'
        : lower(d.columns?.[i] ?? '') !== lower(columns[i])
          ? 'branch'
          : undefined;
    const merged = columns.map((name, i) =>
      renamedBy(i) === 'main' ? (m.columns?.[i] ?? name) : (d.columns?.[i] ?? name),
    );
    for (let i = 0; i < merged.length; i++)
      for (let j = 0; j < merged.length; j++) {
        if (i === j || lower(merged[i]) !== lower(merged[j])) continue;
        if (renamedBy(i) !== 'main' || renamedBy(j) !== 'branch') continue;
        decide(
          clashConflict(
            `${table.name}[${lower(merged[i])}]`,
            `the columns “${columns[i]}” (renamed by Main) and “${columns[j]}” (renamed by the draft) of the table “${table.name}”`,
            { main: merged[i], branch: merged[j] },
            `${columns[i]}, ${columns[j]}`,
          ),
          { side: 'main', table: { base: table, column: i } },
          { side: 'branch', table: { base: table, column: j } },
        );
      }
  }

  // a table renamed by one side to a name the other side added or gave its own table
  const takenBy = (side: Side): Map<string, Undo> => {
    const own = side === 'main' ? ours : theirs;
    const out = new Map<string, Undo>();
    for (const name of addedNames(base, side === 'main' ? main : branch))
      out.set(lower(name), { side, name });
    for (const [table, renamed] of own)
      if (lower(renamed.name) !== lower(table.name))
        out.set(lower(renamed.name), { side, table: { base: table } });
    return out;
  };
  const [byMain, byDraft] = [takenBy('main'), takenBy('branch')];
  for (const [name, draftUndo] of byDraft) {
    const mainUndo = byMain.get(name);
    if (!mainUndo || (!mainUndo.table && !draftUndo.table)) continue;
    // the same table renamed alike by both is one name, not two
    if (mainUndo.table && draftUndo.table && mainUndo.table.base === draftUndo.table.base) continue;
    const thing = (undo: Undo) =>
      undo.table ? `the table “${undo.table.base.name}”` : 'a defined name';
    const spelled = (undo: Undo, side: WorkbookModel, own: Map<TableRange, TableRange>) =>
      undo.table
        ? (own.get(undo.table.base)?.name ?? name)
        : ((side.names ?? []).find((one: DefinedNameModel) => lower(one.name) === name)?.name ??
          name);
    decide(
      clashConflict(
        name,
        `${thing(mainUndo)}, as Main names it, and ${thing(draftUndo)}, as the draft names it`,
        { main: spelled(mainUndo, main, ours), branch: spelled(draftUndo, branch, theirs) },
        [mainUndo, draftUndo].map((undo) => undo.table?.base.name ?? '(none)').join(', '),
      ),
      mainUndo,
      draftUndo,
    );
  }

  if (!undos.length) return { main, branch, kept: [] };
  const kept: NameKept[] = [];
  const out = { main, branch };
  for (const undo of undos) {
    out[undo.side] = undone(out[undo.side], undo, undo.side === 'main' ? ours : theirs);
    if (undo.table) {
      const { base: table, column } = undo.table;
      kept.push({
        tableId: table.id,
        table: table.name,
        ...(column === undefined
          ? {}
          : { columnId: table.columnIds?.[column], column: table.columns?.[column] }),
      });
    }
  }
  return { ...out, kept };
}

/** The side with one change undone: its rename taken back, or its added name left out. */
function undone(
  workbook: WorkbookModel,
  undo: Undo,
  own: Map<TableRange, TableRange>,
): WorkbookModel {
  if (undo.name !== undefined) {
    const gone = lower(undo.name);
    return { ...workbook, names: (workbook.names ?? []).filter((n) => lower(n.name) !== gone) };
  }
  const { base: table, column } = undo.table ?? {};
  const renamed = table && own.get(table);
  if (!table || !renamed) return workbook;
  const columns = new Map<string, string>();
  let name = renamed.name;
  let header: { r: number; c: number; text: string } | undefined;
  if (column === undefined) name = table.name;
  else {
    const was = renamed.columns?.[column];
    const back = table.columns?.[column];
    if (was === undefined || back === undefined) return workbook;
    columns.set(lower(was), back);
    if (renamed.headerRows !== 0) header = { r: renamed.r1, c: renamed.c1 + column, text: back };
  }
  // the side's own formulas name the table and column as they now are
  const names = new Map([[lower(renamed.name), { name, columns }]]);
  const sheets = workbook.sheets.map((sheet) => {
    let cells = sheet.cells;
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const formula = cell.formula && renameStructured(cell.formula, names);
      if (formula !== undefined && formula !== cell.formula) {
        if (cells === sheet.cells) cells = { ...cells };
        cells[key] = { ...cell, formula };
      }
    }
    if (header && sheet.name === renamed.sheet) {
      const key = `${header.r}:${header.c}`;
      const cell = sheet.cells[key];
      if (cells === sheet.cells) cells = { ...cells };
      cells[key] = {
        ...cell,
        r: header.r,
        c: header.c,
        value: header.text,
        text: header.text,
        runs: undefined,
        formula: undefined,
      };
    }
    return cells === sheet.cells ? sheet : { ...sheet, cells };
  });
  const tables = (workbook.tables ?? []).map((one) =>
    one !== renamed
      ? one
      : {
          ...one,
          name,
          columns: one.columns?.map((col, i) => (i === column ? (table.columns?.[i] ?? col) : col)),
        },
  );
  const definedNames = workbook.names?.map((one) => {
    const formula = renameStructured(one.formula, names);
    return formula === one.formula ? one : { ...one, formula };
  });
  return {
    ...workbook,
    sheets,
    tables,
    ...(definedNames ? { names: definedNames } : {}),
  };
}

/** A table part with each name `kept` names set back to the starting point's. */
export function withNamesKept(xml: string, kept: readonly NameKept[]): string {
  const tag = /<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0];
  if (!tag) return xml;
  const id = attribute(tag, 'id');
  let out = xml;
  for (const one of kept) {
    if (one.tableId !== undefined ? one.tableId !== id : attribute(tag, 'name') !== one.table)
      continue;
    if (one.column === undefined) {
      out = out.replace(tag, (open) =>
        open
          .replace(/\bname="[^"]*"/, `name="${escape(one.table)}"`)
          .replace(/\bdisplayName="[^"]*"/, `displayName="${escape(one.table)}"`),
      );
      continue;
    }
    const column = one.column;
    out = out.replace(/<(?:\w+:)?tableColumn\b[^>]*>/g, (open) =>
      (one.columnId !== undefined ? attribute(open, 'id') === one.columnId : false)
        ? open.replace(/\bname="[^"]*"/, `name="${escape(encodeOoxmlText(column))}"`)
        : open,
    );
  }
  return out;
}

const attribute = (text: string, name: string) =>
  new RegExp(`\\b${name}="([^"]*)"`).exec(text)?.[1];

const escape = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
