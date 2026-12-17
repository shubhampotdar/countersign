/**
 * The merge plan: for every sheet of a merged workbook, where each row and
 * column came from (the starting point, Main or the draft) and where each
 * cell takes its visual style from. The merge produces it and the writers
 * follow it, so formatting, widths and heights travel with the rows and
 * columns they belong to.
 */
import { AxisMap, type AppendedRun } from './formula';
import type { NameKept } from './name-clashes';

export type Side = 'main' | 'branch';
export type SourceSide = Side | 'base';

/** Where one row or column of the result came from: its 1-based position on each side that has it. */
export interface Origin {
  base?: number;
  main?: number;
  branch?: number;
  /** a line with content one side or both added past the starting point's end (merge-axis.ts `appendedLines`) */
  appended?: true;
  /** on such a line, where on the other axis each side has content, in the result (merge.ts) */
  across?: Partial<Record<Side, number[]>>;
  /**
   * Other lines of a version that are this line's record, moved (merge.ts `withMovedRecords`):
   * a reference to a cell on one of them points here, where it would otherwise be #REF!
   */
  records?: Partial<Record<SourceSide, number[]>>;
}

export interface StyleSource {
  side: SourceSide;
  r: number;
  c: number;
}

export interface PlanSheet {
  name: string;
  kind: 'three-way' | Side;
  baseName?: string;
  mainName?: string;
  branchName?: string;
  rows: Origin[];
  cols: Origin[];
  /**
   * merged cell key -> where to copy visual style from, for the positions
   * where a side holds a cell; the writers style the empty positions from
   * the sides' own files
   */
  styleFrom: Record<string, StyleSource>;
  /**
   * How many rows Main's sheet counts, when more than its cells reach: an edit deleting a row
   * below the data, which moves what lies past it though no cell's row says so
   */
  mainLength?: number;
  /**
   * How many rows and columns each version's sheet has: a line past the last
   * one the result keeps (a record the other side deleted) is gone, not
   * shifted (range-records.ts, the nineteenth review must 1)
   */
  lengths?: {
    rows: Partial<Record<SourceSide, number>>;
    cols: Partial<Record<SourceSide, number>>;
  };
  /**
   * Each column the draft added to a table under a name Main's table has: the
   * table, the column's place on the draft's sheet, and the name the merge
   * gave it, as Excel names a second one (renames.ts `addedClashes`).
   */
  columnsRenamed?: Array<{ table: string; branchCol: number; to: string }>;
}

export interface MergePlan {
  sheets: PlanSheet[];
  /** the merge had conflicts: what the model decided is not to be filled in from the draft's file */
  conflicted?: true;
  /** the workbook's formats beyond each cell's (cell-format.ts): the default format the draft changed */
  formats?: { default?: 'branch' };
  /** table and column names set back to the starting point's, as a name clash decided (name-clashes.ts) */
  namesKept?: NameKept[];
}

/** The name of the sheet on `side` that a planned sheet comes from, if that side has one. */
export function sourceSheetName(sheet: PlanSheet, side: SourceSide): string | undefined {
  switch (side) {
    case 'main':
      return sheet.mainName;
    case 'branch':
      return sheet.branchName;
    case 'base':
      return sheet.baseName;
  }
}

function originAt(side: SourceSide, position: number): Origin {
  switch (side) {
    case 'main':
      return { main: position };
    case 'branch':
      return { branch: position };
    case 'base':
      return { base: position };
  }
}

/** An axis taken over unchanged from one side: positions 1..length. */
export function sequentialOrigins(length: number, side: SourceSide): Origin[] {
  const out: Origin[] = [];
  for (let position = 1; position <= length; position++) out.push(originAt(side, position));
  return out;
}

/** Whether every position of the axis is `side`'s own position, in place. */
/**
 * Whether the side's lines keep their positions: each the same line of the
 * side, in order, with only new lines after the last (an appended column
 * moves nothing).
 */
export function keepsPositions(origins: Origin[], side: SourceSide): boolean {
  let end = origins.length;
  while (end > 0 && origins[end - 1][side] === undefined) end--;
  return origins.slice(0, end).every((origin, i) => origin[side] === i + 1);
}

export function isIdentityAxis(origins: Origin[], side: SourceSide): boolean {
  return origins.every((origin, i) => origin[side] === i + 1);
}

/**
 * Positions on `side` (1..sourceLength) -> positions in the result, as
 * formulas need them rewritten. A position past the side's last line moves as
 * that line did, less the side's lines deleted after it: lines the result has
 * past it came from the other side's cells typed below the data, not from
 * rows inserted above the empty rows beyond (align.ts `axisMapFrom`).
 */
export function axisMapFromOrigins(
  origins: Origin[],
  side: SourceSide,
  sourceLength: number,
): AxisMap {
  const map = Array.from({ length: sourceLength + 1 }, () => 0);
  let last: { from: number; to: number } | undefined;
  origins.forEach((origin, i) => {
    const position = origin[side];
    if (position === undefined || position > sourceLength) return;
    map[position] = i + 1;
    if (!last || position > last.from) last = { from: position, to: i + 1 };
  });
  if (last)
    return new AxisMap(map, last.to - sourceLength, appendedRun(origins, side)).withRecords(
      recordsOf(origins, side),
    );
  // an empty sheet on this side: the result's lines are the other side's typing, and move nothing
  return new AxisMap(map, sourceLength ? origins.length - sourceLength : 0);
}

/** Each line of `side` that is a moved record's, to the result's line holding the record (1-based). */
export function recordsOf(origins: readonly Origin[], side: SourceSide): Map<number, number> {
  const out = new Map<number, number>();
  origins.forEach((origin, i) => {
    for (const line of origin.records?.[side] ?? []) out.set(line, i + 1);
  });
  return out;
}

/** The lines added past the starting point's end, as `side` sees them; undefined when there are none. */
function appendedRun(origins: Origin[], side: SourceSide): AppendedRun | undefined {
  let start = 0;
  let end = 0;
  const lines = new Set<number>();
  const mine = new Map<number, readonly number[]>();
  const theirs = new Map<number, readonly number[]>();
  origins.forEach((origin, i) => {
    if (!origin.appended) return;
    start ||= i + 1;
    end = i + 1;
    for (const one of ['main', 'branch'] as const) {
      const at = origin.across?.[one];
      if (at) (one === side ? mine : theirs).set(i + 1, at);
    }
    if (origin[side] !== undefined) lines.add(origin[side]);
  });
  if (!start) return undefined;
  if (!lines.size) return { start, end, first: Infinity, last: Infinity, mine, theirs };
  // in a loop: a spread of a long block's lines overflows the stack
  let [first, last] = [Infinity, -Infinity];
  for (const line of lines) {
    if (line < first) first = line;
    if (line > last) last = line;
  }
  return { start, end, first, last, mine, theirs };
}

/** Position on `side` -> 1-based position in the merged axis; 0 where the result does not have it. */
export function mergedIndex(origins: Origin[], side: SourceSide): Int32Array {
  let last = 0;
  for (const origin of origins) last = Math.max(last, origin[side] ?? 0);
  const index = new Int32Array(last + 1);
  origins.forEach((origin, i) => {
    const position = origin[side];
    if (position !== undefined) index[position] = i + 1;
  });
  return index;
}
