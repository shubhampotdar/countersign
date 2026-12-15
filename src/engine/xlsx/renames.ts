/**
 * Tables and their columns renamed on one side, carried through the other
 * side's formulas (the ninth review, item 9: Main renamed Table1 to Sales,
 * the draft added F1 = Table1[[#Totals],[Amt]]*2, and the merge wrote a
 * formula naming a table the workbook no longer had). Excel renames every
 * reference in a workbook when a table or a column is renamed, so each side's
 * own formulas use its own names; the merge rewrites a side's formula into the
 * merged workbook's names, as it moves its references through that side's
 * rows, columns and sheets.
 *
 * A side's table is the starting point's when it has its id (Excel keeps a
 * table's id, and each column's, through a rename), else its name, or, among
 * those left, the one on the same sheet (renamed or not) with the same columns, or else at the
 * same place with as many columns. The merged name is Main's when Main
 * renamed it, else the draft's; a column's the same, by its id, or by its
 * place in the table when both have as many columns and no ids.
 */
import type { SheetTransform } from './formula';
import type { Side, SourceSide } from './plan';
import type { TableRange } from './types';

/** For one side: its table names (lower-cased) -> the merged name, and its column names -> the merged ones. */
type SideNames = Map<string, { name: string; columns: Map<string, string> }>;

export interface TableNaming {
  /** A side's formula with its table and column names as the merged workbook has them. */
  rewrite: Record<SourceSide, (formula: string) => string>;
  /** A side's tables under the merged names. */
  tables: Record<SourceSide, TableRange[]>;
  /**
   * What the other side removed, as this side names it (`namedIn`'s keys: a
   * table, or a table's column): a formula of the side that names one
   * breaks. Main's removals, and the columns the draft deleted from a table
   * (the patch writer narrows Main's table with them); a table the draft
   * removes stays as Main's, whose table part is kept (unmodelled.ts).
   */
  removedFor: Record<Side, ReadonlySet<string>>;
  /**
   * A column the draft added to a table under a name Main's table has too:
   * named as Excel names a second one, the next free number after it
   * ("Note2"), in its header cell and in the draft's formulas.
   */
  addedRenamed: AddedRename[];
}

/** A column the draft added to a table, renamed because Main's table has one of that name. */
export interface AddedRename {
  /** the draft's table, and its sheet as the draft names it */
  table: TableRange;
  /** the column's place in the draft's table, from its first column */
  index: number;
  from: string;
  to: string;
}

/**
 * Whether Main's column `mainColumn` of sheet `mainSheet` and the draft's
 * `draftColumn` of `draftSheet` are one column in the merged file (each
 * sheet as its side names it).
 */
export type OneColumn = (
  mainSheet: string,
  mainColumn: number,
  draftSheet: string,
  draftColumn: number,
) => boolean;

/**
 * The columns the draft added to a table (not the starting point's, by id or
 * else by name) whose names Main's table has, each with the name Excel gives
 * a second one: the name and the next free number, from 2. A column the
 * pairing made one with Main's of that name (both added it at the same
 * place) is no clash: one column keeps its name.
 */
function addedClashes(
  base: TableRange,
  ours: TableRange,
  theirs: TableRange,
  oneColumn?: OneColumn,
): AddedRename[] {
  const baseIds = new Set(base.columnIds ?? []);
  const baseNames = new Set((base.columns ?? []).map(lower));
  const taken = new Set([...(ours.columns ?? []), ...(theirs.columns ?? [])].map(lower));
  const mainNames = new Set((ours.columns ?? []).map(lower));
  const out: AddedRename[] = [];
  (theirs.columns ?? []).forEach((column, index) => {
    const id = theirs.columnIds?.[index];
    const added =
      id !== undefined && base.columnIds?.length ? !baseIds.has(id) : !baseNames.has(lower(column));
    if (!added || !mainNames.has(lower(column))) return;
    const mains = (ours.columns ?? []).flatMap((name, j) =>
      lower(name) === lower(column) ? [j] : [],
    );
    if (mains.some((j) => oneColumn?.(ours.sheet, ours.c1 + j, theirs.sheet, theirs.c1 + index)))
      return;
    // Main's own column of that name, when it is the starting point's renamed or one Main added
    let n = 2;
    while (taken.has(lower(`${column}${n}`))) n++;
    const to = `${column}${n}`;
    taken.add(lower(to));
    out.push({ table: theirs, index, from: column, to });
  });
  return out;
}

const lower = (text: string) => text.toLowerCase();
const columnsOf = (table: TableRange) => (table.columns ?? []).map(lower).join('\u0000');

/** Each of the starting point's tables (by lower-cased name) -> the side's table it is. */
function paired(
  base: readonly TableRange[],
  side: readonly TableRange[],
  sheets?: Map<string, SheetTransform>,
): Map<string, TableRange> {
  // the sheet a starting point's table is on, as the side names it
  const sheetOf = (table: TableRange) =>
    lower(sheets?.get(lower(table.sheet))?.newName ?? table.sheet);
  const out = new Map<string, TableRange>();
  const left = new Set(side);
  const byName = new Map(side.map((table) => [lower(table.name), table]));
  const byId = new Map(side.filter((table) => table.id).map((table) => [table.id, table]));
  const unmatched: TableRange[] = [];
  for (const table of base) {
    const sameId = table.id ? byId.get(table.id) : undefined;
    const same =
      sameId && lower(sameId.sheet) === sheetOf(table) ? sameId : byName.get(lower(table.name));
    if (same) {
      out.set(lower(table.name), same);
      left.delete(same);
    } else unmatched.push(table);
  }
  const unique = (table: TableRange, alike: (one: TableRange) => boolean) => {
    const found = [...left].filter((one) => lower(one.sheet) === sheetOf(table) && alike(one));
    return found.length === 1 ? found[0] : undefined;
  };
  for (const table of unmatched) {
    const found =
      unique(table, (one) => columnsOf(one) === columnsOf(table)) ??
      unique(
        table,
        (one) =>
          one.c1 === table.c1 &&
          one.c2 - one.c1 === table.c2 - table.c1 &&
          (one.columns ?? []).length === (table.columns ?? []).length,
      );
    if (!found) continue;
    out.set(lower(table.name), found);
    left.delete(found);
  }
  return out;
}

/** The name a side gives the starting point's `i`th column: by the column's id, or by its place when neither has ids and the counts agree. */
function columnOf(base: TableRange, side: TableRange | undefined, i: number): string | undefined {
  if (!side?.columns) return undefined;
  const id = base.columnIds?.[i];
  if (id !== undefined && side.columnIds) {
    const at = side.columnIds.indexOf(id);
    return at < 0 ? undefined : side.columns[at];
  }
  return side.columns.length === (base.columns ?? []).length ? side.columns[i] : undefined;
}

/** The merged names, and how each side's formulas reach them. */
export function tableNaming(
  sides: Record<SourceSide, readonly TableRange[] | undefined>,
  /** each side's sheets, by the starting point's lower-cased names: where a renamed sheet's tables are */
  sheets?: Record<Side, Map<string, SheetTransform>>,
  /** which columns of Main's and the draft's are one in the merged file */
  oneColumn?: OneColumn,
): TableNaming {
  const base = sides.base ?? [];
  const main = paired(base, sides.main ?? [], sheets?.main);
  const branch = paired(base, sides.branch ?? [], sheets?.branch);
  const names: Record<SourceSide, SideNames> = {
    base: new Map(),
    main: new Map(),
    branch: new Map(),
  };
  /** each side's table -> the merged table, for the tables list */
  const renamedTable = new Map<TableRange, { name: string; columns?: string[] }>();
  const removedByMain = new Set<string>();
  const removedByDraft = new Set<string>();
  const addedRenamed: AddedRename[] = [];
  for (const table of base) {
    const key = lower(table.name);
    const ours = main.get(key);
    const theirs = branch.get(key);
    if (!ours && theirs) removedByMain.add(lower(theirs.name));
    // a column Main deleted from the table: its id gone from Main's
    if (ours && theirs && table.columnIds && ours.columnIds)
      (table.columns ?? []).forEach((_, i) => {
        const column = columnOf(table, theirs, i);
        if (!ours.columnIds?.includes(table.columnIds?.[i] ?? '') && column !== undefined)
          removedByMain.add(`${lower(theirs.name)}[${lower(column)}]`);
      });
    // a column the draft deleted from the table: its id gone from the draft's
    if (ours && theirs && table.columnIds && theirs.columnIds)
      (table.columns ?? []).forEach((_, i) => {
        const column = columnOf(table, ours, i);
        if (!theirs.columnIds?.includes(table.columnIds?.[i] ?? '') && column !== undefined)
          removedByDraft.add(`${lower(ours.name)}[${lower(column)}]`);
      });
    const name =
      ours && ours.name !== table.name ? ours.name : (theirs?.name ?? ours?.name ?? table.name);
    const baseColumns = table.columns ?? [];
    const pick = (side: TableRange | undefined, i: number) => columnOf(table, side, i);
    const columnAt = (i: number): string => {
      const mine = pick(ours, i);
      if (mine !== undefined && lower(mine) !== lower(baseColumns[i])) return mine;
      return pick(theirs, i) ?? mine ?? baseColumns[i];
    };
    const merged = baseColumns.map((_, i) => columnAt(i));
    const clashes = ours && theirs ? addedClashes(table, ours, theirs, oneColumn) : [];
    addedRenamed.push(...clashes);
    for (const [side, own] of [
      ['base', table],
      ['main', ours],
      ['branch', theirs],
    ] as const) {
      if (!own) continue;
      const columns = new Map<string, string>();
      baseColumns.forEach((_, i) => {
        const column = pick(own, i);
        if (column !== undefined && column !== merged[i]) columns.set(lower(column), merged[i]);
      });
      // the draft's added column that Main's table has a column of the same name for
      if (side === 'branch') for (const clash of clashes) columns.set(lower(clash.from), clash.to);
      if (own.name !== name || columns.size) names[side].set(lower(own.name), { name, columns });
      if (own.name !== name || columns.size)
        renamedTable.set(own, {
          name,
          columns: own.columns?.map((column) => columns.get(lower(column)) ?? column),
        });
    }
  }
  const tablesOf = (side: SourceSide): TableRange[] =>
    (sides[side] ?? []).map((table) => {
      const renamed = renamedTable.get(table);
      return renamed ? { ...table, ...renamed } : table;
    });
  const rewriter = (side: SourceSide) => (formula: string) =>
    names[side].size ? renameStructured(formula, names[side]) : formula;
  return {
    rewrite: { base: rewriter('base'), main: rewriter('main'), branch: rewriter('branch') },
    tables: { base: tablesOf('base'), main: tablesOf('main'), branch: tablesOf('branch') },
    removedFor: { main: removedByDraft, branch: removedByMain },
    addedRenamed,
  };
}

/** A table's name just before a "[": letters, digits, _ . and \ (Excel's name characters). */
const TABLE_BEFORE = /([A-Za-z_\\À-￿][\w.\\À-￿]*)$/;

/**
 * The formula with each structured reference to a table in `names` naming
 * the merged table, and its columns the merged columns. Text in quotes is
 * left alone; a column's special characters stay escaped with an apostrophe.
 */
export function renameStructured(formula: string, names: SideNames): string {
  return eachTable(formula, (table, brackets) => {
    const naming = names.get(lower(table));
    return naming && naming.name + renameColumns(brackets, naming.columns);
  });
}

/**
 * What a formula's structured references name: each table, and each column
 * as `table[column]`, lower-cased, to the text it was written as.
 */
export function namedIn(formula: string): Map<string, string> {
  const out = new Map<string, string>();
  eachTable(formula, (table, brackets) => {
    out.set(lower(table), table);
    eachItem(brackets, (column) => {
      out.set(`${lower(table)}[${lower(column)}]`, `${table}[${column}]`);
      return undefined;
    });
    return undefined;
  });
  return out;
}

/** The formula with each structured reference to something in `removed` (`namedIn`'s keys) as #REF!, as Excel breaks one. */
export function withTablesBroken(formula: string, removed: ReadonlySet<string>): string {
  return eachTable(formula, (table, brackets) => {
    let gone = removed.has(lower(table));
    eachItem(brackets, (column) => {
      gone ||= removed.has(`${lower(table)}[${lower(column)}]`);
      return undefined;
    });
    return gone ? '#REF!' : undefined;
  });
}

/**
 * Visits each structured reference (a table's name and its brackets) outside
 * quotes; the formula with each one `visit` returns text for put in its place.
 */
function eachTable(
  formula: string,
  visit: (table: string, brackets: string) => string | undefined,
): string {
  let out = '';
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      const end = quoteEnd(formula, i);
      out += formula.slice(i, end + 1);
      i = end;
      continue;
    }
    if (ch !== '[') {
      out += ch;
      continue;
    }
    const end = bracketEnd(formula, i);
    const before = TABLE_BEFORE.exec(out);
    const table = before && !/[!\]]$/.test(out.slice(0, before.index)) ? before[1] : undefined;
    const replaced = table && end >= 0 ? visit(table, formula.slice(i, end + 1)) : undefined;
    if (replaced === undefined) {
      out += ch;
      continue;
    }
    out = out.slice(0, out.length - (table ?? '').length) + replaced;
    i = end;
  }
  return out;
}

/** A structured reference's brackets ([Amt], [[#Totals],[Amt]], [@Amt]) with its columns renamed. */
function renameColumns(brackets: string, columns: Map<string, string>): string {
  if (!columns.size) return brackets;
  return eachItem(brackets, (column) => {
    const renamed = columns.get(lower(column));
    return renamed?.replace(/(['#[\]])/g, "'$1");
  });
}

/**
 * Visits each column a structured reference's brackets name, unescaped; the
 * brackets with each one `visit` returns text for (escaped already) put in its place.
 */
function eachItem(brackets: string, visit: (column: string) => string | undefined): string {
  const inner = brackets.slice(1, -1);
  const one = (item: string): string => {
    const at = item.startsWith('@') ? '@' : '';
    const text = item.slice(at.length);
    if (text.startsWith('#') || text === '') return item;
    const replaced = visit(text.replace(/'(.)/g, '$1').trim());
    return replaced === undefined ? item : at + replaced;
  };
  if (!inner.startsWith('[') && !inner.startsWith('@[')) return `[${one(inner)}]`;
  // a list of bracketed items: [#Totals],[Amt] or [Amt]:[Tax] or @[Amt]
  let out = '';
  for (let i = 0; i < inner.length; i++) {
    if (inner[i] !== '[') {
      out += inner[i];
      continue;
    }
    const end = bracketEnd(inner, i);
    if (end < 0) return brackets;
    out += `[${one(inner.slice(i + 1, end))}]`;
    i = end;
  }
  return `[${out}]`;
}

function quoteEnd(text: string, start: number): number {
  const quote = text[start];
  for (let i = start + 1; i < text.length; i++) {
    if (text[i] !== quote) continue;
    if (text[i + 1] === quote) {
      i++;
      continue;
    }
    return i;
  }
  return text.length - 1;
}

function bracketEnd(text: string, start: number): number {
  let depth = 0;
  for (let i = start; i < text.length; i++) {
    const ch = text[i];
    if (ch === "'") {
      i++;
      continue;
    }
    if (ch === '[') depth++;
    else if (ch === ']' && --depth === 0) return i;
  }
  return -1;
}
