/**
 * The conflicts a workbook merge can raise, as a person sees them: what each
 * side did, in words, and the choices offered. The ids are stable across
 * merges of the same versions, so a decision recorded once is found again.
 */
import type { ConflictVersion, MergeConflict } from '../types';
import { colToLetters, toA1 } from './a1';
import type { Side } from './plan';
import { cellsOnLine, isEmptyCell, type CellModel, type SheetModel } from './types';
import type { RowDispute } from './readings';
import { offsetFormula } from './formula';
import { displayFormula } from './stored-form';
import { formatValue } from './values';

export type Axis = 'row' | 'col';

/** A row or column summary shows this many values, enough to recognise the line. */
const LINE_SUMMARY_VALUES = 6;

/** A side as the subject of a sentence. */
function sideSubject(side: Side): string {
  return side === 'main' ? 'Main' : 'This draft';
}

/** A side later in a sentence. */
function sideObject(side: Side): string {
  return side === 'main' ? 'Main' : 'this draft';
}

/** A side as the owner of edits ("Main’s edits", "the draft’s edits"). */
function sideOwner(side: Side): string {
  return side === 'main' ? 'Main' : 'the draft';
}

function otherSide(side: Side): Side {
  return side === 'main' ? 'branch' : 'main';
}

/** What a conflict shows of one cell. */
export function describeCell(cell: CellModel | undefined, address?: string): ConflictVersion {
  const empty = isEmptyCell(cell);
  return {
    exists: !empty,
    text: !cell || empty ? '(empty)' : (cell.text ?? formatValue(cell.value, cell.numFmt)),
    formula: cell?.formula ? '=' + displayFormula(cell.formula) : undefined,
    address,
  };
}

/** The first few values of a row or column, joined: how a conflict shows a whole line. */
export function lineSummary(sheet: SheetModel, axis: Axis, index: number): string {
  const parts: string[] = [];
  for (const cell of cellsOnLine(sheet, axis, index)) {
    if (parts.length >= LINE_SUMMARY_VALUES) break;
    if (!isEmptyCell(cell)) parts.push(cell.text ?? formatValue(cell.value, cell.numFmt));
  }
  return parts.join(' · ') || '(empty)';
}

/** One side deleted a sheet the other side edited. Decisions: 'delete' or 'keep'. */
export function sheetDeleteEditConflict(sheetName: string, deletedBy: Side): MergeConflict {
  const keptBy = otherSide(deletedBy);
  const version = (side: Side): ConflictVersion => ({
    exists: side === keptBy,
    text: side === keptBy ? 'Sheet kept and edited' : 'Sheet deleted',
  });
  return {
    id: `sheet|${sheetName}`,
    kind: 'sheet-delete-edit',
    sheet: sheetName,
    location: 'Whole sheet',
    description: `${sideSubject(deletedBy)} deleted the sheet “${sheetName}”, but ${sideObject(keptBy)} changed it.`,
    base: { exists: true, text: 'Sheet present' },
    main: version('main'),
    branch: version('branch'),
    options: [
      { key: 'delete', label: 'Delete the sheet' },
      { key: 'keep', label: `Keep the sheet with ${sideOwner(keptBy)}’s edits` },
    ],
    allowCustom: false,
  };
}

/** Both sides renamed a sheet, differently. Decisions: 'main', 'branch' or a typed name. */
export function sheetRenameConflict(
  baseName: string,
  mainName: string,
  branchName: string,
): MergeConflict {
  return {
    id: `rename|${baseName}`,
    kind: 'sheet-rename',
    sheet: baseName,
    location: 'Sheet name',
    description: `Both sides renamed the sheet “${baseName}” differently.`,
    base: { exists: true, text: baseName },
    main: { exists: true, text: mainName },
    branch: { exists: true, text: branchName },
    options: [
      { key: 'main', label: `Use “${mainName}”` },
      { key: 'branch', label: `Use “${branchName}”` },
    ],
    allowCustom: true,
  };
}

/**
 * Two different sheets would take one name (sheet names do not depend on
 * case): Main's sheet and the draft's, each named so by its side, a rename or
 * an added sheet (the sixteenth review, should 3 and minor 3). Each option
 * keeps both sheets' data and says what each is called. Decisions: 'main' or
 * 'branch'.
 */
export function sheetNameClashConflict(clash: {
  name: string;
  /** what each side's sheet is, e.g. "Main renamed “T” to “q2”" */
  main: string;
  branch: string;
  /** each option's names, e.g. "“q2” is Main’s sheet (was “T”); the draft’s keeps “S”" */
  mainKeeps: string;
  branchKeeps: string;
}): MergeConflict {
  return {
    id: `nameclash|${clash.name.toLowerCase()}`,
    kind: 'sheet-rename',
    sheet: clash.name,
    location: 'Sheet name',
    description: `Two different sheets would be called “${clash.name}” (sheet names do not depend on case). One keeps the name and the other its own; neither sheet’s content is lost.`,
    main: { exists: true, text: clash.main },
    branch: { exists: true, text: clash.branch },
    options: [
      { key: 'main', label: clash.mainKeeps },
      { key: 'branch', label: clash.branchKeeps },
    ],
    allowCustom: false,
  };
}

/**
 * Both sides added a sheet with the same name and different contents.
 * Decisions: 'main' or 'branch' (one sheet kept), or 'both': the draft's
 * kept as `otherName` ("Name (2)"), its formulas pointing at it there (the
 * seventeenth review, c02: one side's formulas showed #REF!).
 */
export function sheetAddAddConflict(sheetName: string, otherName?: string): MergeConflict {
  return {
    id: `addadd|${sheetName}`,
    kind: 'sheet-add-add',
    sheet: sheetName,
    location: 'Whole sheet',
    description: `Both sides added a sheet called “${sheetName}” with different contents.`,
    main: { exists: true, text: 'Main’s new sheet' },
    branch: { exists: true, text: 'Draft’s new sheet' },
    options: [
      { key: 'main', label: 'Keep Main’s sheet' },
      { key: 'branch', label: 'Keep the draft’s sheet' },
      ...(otherName === undefined
        ? []
        : [
            {
              key: 'both',
              label: `Keep both: Main’s as “${sheetName}”, the draft’s as “${otherName}”`,
            },
          ]),
    ],
    allowCustom: false,
  };
}

export interface LineDeleteEdit {
  axis: Axis;
  /** the merged sheet's name */
  sheetName: string;
  base: SheetModel;
  main: SheetModel;
  branch: SheetModel;
  /** 1-based position at the starting point */
  basePosition: number;
  /** 1-based positions on each side; 0 on the side that deleted the line */
  mainPosition: number;
  branchPosition: number;
  deletedBy: Side;
  label: string | undefined;
}

/** A line's content: each value by its place along the line, empty for a line with none. */
function lineContent(sheet: SheetModel, axis: Axis, index: number): string {
  return cellsOnLine(sheet, axis, index)
    .filter((cell) => !isEmptyCell(cell))
    .map((cell) => `${axis === 'row' ? cell.c : cell.r}=${JSON.stringify(cell.value)}`)
    .join(';');
}

/**
 * Where the side that deleted a line has a line of the same content that the
 * starting point did not: the line cut and inserted there (there are no
 * moves, so the merge reads it as deleted and inserted). 0 when there is none.
 */
function insertedCopy(line: LineDeleteEdit): number {
  const { axis, basePosition } = line;
  const content = lineContent(line.base, axis, basePosition);
  if (!content) return 0;
  const [sheet, length] =
    line.deletedBy === 'main'
      ? [line.main, axis === 'row' ? line.main.rowCount : line.main.colCount]
      : [line.branch, axis === 'row' ? line.branch.rowCount : line.branch.colCount];
  const baseLength = axis === 'row' ? line.base.rowCount : line.base.colCount;
  for (let at = 1; at <= baseLength; at++)
    if (at !== basePosition && lineContent(line.base, axis, at) === content) return 0;
  for (let at = 1; at <= length; at++) if (lineContent(sheet, axis, at) === content) return at;
  return 0;
}

/**
 * One side deleted a row or column the other side edited. Decisions: 'delete'
 * or 'keep'. Where the deleting side has the same content elsewhere, the line
 * was cut and inserted there: the words say so (the twelfth review, should 5).
 */
export function lineDeleteEditConflict(line: LineDeleteEdit): MergeConflict {
  const { axis, basePosition, deletedBy, label } = line;
  const word = axis === 'row' ? 'row' : 'column';
  const capitalised = axis === 'row' ? 'Row' : 'Column';
  const where =
    axis === 'row'
      ? `${capitalised} ${basePosition}`
      : `${capitalised} ${colToLetters(basePosition)}`;
  const named = label ? ` (“${label}”)` : '';
  const copy = insertedCopy(line);
  // as the deleting side numbers it
  const copyName = axis === 'row' ? String(copy) : colToLetters(copy);
  const version = (sheet: SheetModel, position: number): ConflictVersion => ({
    exists: !!position,
    text: position
      ? lineSummary(sheet, axis, position)
      : copy
        ? `${capitalised} moved to ${copyName}`
        : `${capitalised} deleted`,
  });
  return {
    id: `${axis}|${line.base.name}|${basePosition}`,
    kind: axis === 'row' ? 'row-delete-edit' : 'col-delete-edit',
    sheet: line.sheetName,
    location: `${where} (at the starting point)`,
    label,
    description: copy
      ? `${sideSubject(deletedBy)} removed this ${word}${named} here and inserted the same content as ${word} ${copyName}, but ${sideObject(otherSide(deletedBy))} edited it here. The merge cannot follow a moved ${word}: ${sideOwner(otherSide(deletedBy))}’s edits stay only if it is kept here, next to the copy.`
      : `${sideSubject(deletedBy)} deleted this ${word}${named}, but ${sideObject(otherSide(deletedBy))} edited it.`,
    base: { exists: true, text: lineSummary(line.base, axis, basePosition) },
    main: version(line.main, line.mainPosition),
    branch: version(line.branch, line.branchPosition),
    options: copy
      ? [
          {
            key: 'delete',
            label: `Remove it here, keeping ${sideOwner(deletedBy)}’s ${word} ${copyName} (${sideOwner(otherSide(deletedBy))}’s edits to it are lost)`,
          },
          {
            key: 'keep',
            label: `Keep it here with ${sideOwner(otherSide(deletedBy))}’s edits, as well as ${word} ${copyName}`,
          },
        ]
      : [
          { key: 'delete', label: `Delete the ${word}` },
          {
            key: 'keep',
            label: `Keep the ${word} with ${sideOwner(otherSide(deletedBy))}’s edits`,
          },
        ],
    allowCustom: false,
  };
}

/** An array formula or a data table, as the starting point's lines it covers on the side that has it. */
export interface Span {
  kind: 'array formula' | 'data table';
  /** its range on that side, as Excel writes it */
  ref: string;
  /** the starting point's lines (1-based) it covers, in order */
  lines: number[];
}

/**
 * One side deleted some, not all, of the lines of an array formula or a data
 * table the other side has. Excel refuses that (`You can't change part of an
 * array`), so the line is kept; the conflict says why. Decision: 'keep'.
 */
export function lineCutsSpanConflict(
  line: LineDeleteEdit & { span: Span; owner: Side },
): MergeConflict {
  const { axis, basePosition, deletedBy, span, owner } = line;
  const word = axis === 'row' ? 'row' : 'column';
  const capitalised = axis === 'row' ? 'Row' : 'Column';
  const where = axis === 'row' ? String(basePosition) : colToLetters(basePosition);
  const version = (sheet: SheetModel, position: number): ConflictVersion => ({
    exists: !!position,
    text: position ? lineSummary(sheet, axis, position) : `${capitalised} deleted`,
  });
  return {
    id: `${axis}|${line.base.name}|${basePosition}`,
    kind: axis === 'row' ? 'row-delete-edit' : 'col-delete-edit',
    sheet: line.sheetName,
    location: `${capitalised} ${where} (at the starting point)`,
    label: line.label,
    description: `${sideSubject(deletedBy)} deleted this ${word}, which is part of the ${span.kind} at ${span.ref} in ${sideOwner(owner)}’s version. Excel cannot delete part of an ${span.kind}, so the ${word} is kept: delete the whole ${span.kind} first to remove it.`,
    base: { exists: true, text: lineSummary(line.base, axis, basePosition) },
    main: version(line.main, line.mainPosition),
    branch: version(line.branch, line.branchPosition),
    options: [{ key: 'keep', label: `Keep the ${word}` }],
    allowCustom: false,
  };
}

/** One cell on each side, and its position there. */
export interface CellVersion {
  cell: CellModel | undefined;
  r: number;
  c: number;
}

export interface CellEditEdit {
  /** the merged sheet's name and the cell's position in it */
  sheetName: string;
  r: number;
  c: number;
  /** the starting point's sheet name, which keeps the id stable when a side renames the sheet */
  baseSheetName: string;
  label: string | undefined;
  base: CellVersion;
  main: CellVersion;
  branch: CellVersion;
}

function describeVersion({ cell, r, c }: CellVersion): ConflictVersion {
  return describeCell(cell, toA1(r, c));
}

/** Both sides changed a cell to different things. Decisions: 'main', 'branch', 'base' or a typed value. */
export function cellConflict(edit: CellEditEdit): MergeConflict {
  return {
    id: `cell|${edit.baseSheetName}|${edit.base.r}|${edit.base.c}`,
    kind: 'cell',
    sheet: edit.sheetName,
    location: toA1(edit.r, edit.c),
    label: edit.label,
    description: 'Both Main and this draft changed this cell to different things.',
    base: describeVersion(edit.base),
    main: describeVersion(edit.main),
    branch: describeVersion(edit.branch),
    options: [
      { key: 'main', label: 'Keep Main' },
      { key: 'branch', label: 'Use the draft' },
      { key: 'base', label: 'Revert to the starting point' },
    ],
    allowCustom: true,
  };
}

export interface DanglingReference {
  side: Side;
  /** the merged sheet's name and the cell's position in it */
  sheetName: string;
  r: number;
  c: number;
  /** the cell as it is on `side`, in that side's sheet */
  source: CellModel;
  sourceSheetName: string;
  label: string | undefined;
}

/**
 * A formula taken from one side refers to a row, column or sheet the other
 * side deleted, so it would become #REF!. Decisions: 'accept', 'clear' or a
 * typed value.
 */
export function danglingReferenceConflict(ref: DanglingReference): MergeConflict {
  const { side, source } = ref;
  const version = describeCell(source, toA1(source.r, source.c));
  return {
    id: `ref|${side}|${ref.sourceSheetName}|${source.r}|${source.c}`,
    kind: 'cell',
    sheet: ref.sheetName,
    location: toA1(ref.r, ref.c),
    label: ref.label,
    description: `${sideSubject(side)} has a formula here that refers to cells the other side deleted, so it would break (#REF!).`,
    ...(side === 'main' ? { main: version } : { branch: version }),
    options: [
      { key: 'accept', label: 'Keep it as merged (#REF!)' },
      { key: 'clear', label: 'Clear the cell' },
    ],
    allowCustom: true,
  };
}

/**
 * A formula one side added or edited uses a defined name the other side
 * deleted (#NAME?), or a table it removed (#REF!), so it would break.
 * Decisions: 'accept', 'clear' or a typed value, as for a dangling reference.
 */
export function deletedNameConflict(
  ref: DanglingReference & { name: string; table?: boolean },
): MergeConflict {
  const { side, source } = ref;
  const what = !ref.table ? 'the name' : ref.name.includes('[') ? 'the table column' : 'the table';
  const error = ref.table ? '#REF!' : '#NAME?';
  const version = describeCell(source, toA1(source.r, source.c));
  return {
    id: `name|${side}|${ref.sourceSheetName}|${source.r}|${source.c}`,
    kind: 'cell',
    sheet: ref.sheetName,
    location: toA1(ref.r, ref.c),
    label: ref.label,
    description: `${sideSubject(side)} has a formula here that uses ${what} “${ref.name}”, which the other side deleted, so it would break (${error}).`,
    ...(side === 'main' ? { main: version } : { branch: version }),
    options: [
      { key: 'accept', label: `Keep it as merged (${error})` },
      { key: 'clear', label: 'Clear the cell' },
    ],
    allowCustom: true,
  };
}

export interface LineReplace {
  axis: Axis;
  /** the merged sheet's name */
  sheetName: string;
  base: SheetModel;
  main: SheetModel;
  branch: SheetModel;
  /** the lines [from, to) of the starting point, 1-based, that both sides replaced (each deleted by one side or both) */
  from: number;
  to: number;
  /** the lines each side put in their place */
  mainLines: number[];
  branchLines: number[];
}

/** At most this many lines of each version are shown in a replace conflict. */
const REPLACE_SHOWN = 5;

/** The lines as a replace conflict shows them, at most REPLACE_SHOWN and a count of the rest. */
function shownLines(sheet: SheetModel, axis: Axis, lines: number[]): string[] {
  const shown = lines.slice(0, REPLACE_SHOWN).map((line) => lineSummary(sheet, axis, line));
  if (lines.length > REPLACE_SHOWN) shown.push(`… and ${lines.length - REPLACE_SHOWN} more`);
  return shown;
}

function linesText(sheet: SheetModel, axis: Axis, lines: number[]): string {
  return shownLines(sheet, axis, lines).join('\n');
}

/**
 * Both sides deleted the same rows or columns and put different ones in their
 * place: one side's lines stay, never both. Decisions: 'main' or 'branch'.
 */
export function lineReplaceConflict(line: LineReplace): MergeConflict {
  const { axis, from, to } = line;
  const name = (position: number) => (axis === 'row' ? `${position}` : colToLetters(position));
  const plural = axis === 'row' ? 'Rows' : 'Columns';
  const where =
    to - from === 1
      ? `${axis === 'row' ? 'Row' : 'Column'} ${name(from)}`
      : `${plural} ${name(from)}–${name(to - 1)}`;
  const word = axis === 'row' ? 'rows' : 'columns';
  const baseLines = Array.from({ length: to - from }, (_, i) => from + i);
  return {
    // the end is in the id for the self-check, which excuses the lines a person dropped
    id: `${axis}replace|${line.base.name}|${from}|${to}`,
    kind: axis === 'row' ? 'row-replace' : 'col-replace',
    sheet: line.sheetName,
    location: `${where} (at the starting point)`,
    description: `Both Main and this draft replaced these ${word}, differently. Only one version can stay.`,
    base: { exists: true, text: linesText(line.base, axis, baseLines) },
    main: { exists: line.mainLines.length > 0, text: linesText(line.main, axis, line.mainLines) },
    branch: {
      exists: line.branchLines.length > 0,
      text: linesText(line.branch, axis, line.branchLines),
    },
    options: [
      {
        key: 'main',
        label: `Keep Main’s ${word}`,
        lines: shownLines(line.main, axis, line.mainLines),
      },
      {
        key: 'branch',
        label: `Use the draft’s ${word}`,
        lines: shownLines(line.branch, axis, line.branchLines),
      },
    ],
    allowCustom: false,
  };
}

export interface LineReplaceEdit {
  /** the merged sheet's name */
  sheetName: string;
  base: SheetModel;
  main: SheetModel;
  branch: SheetModel;
  /** the rows [from, to) of the starting point, 1-based, that one side replaced and the other edited */
  from: number;
  to: number;
  replacedBy: Side;
  /** the rows the replacing side put in their place, on that side */
  newLines: number[];
  /** where the editing side has the starting point's rows, in order */
  editedLines: number[];
}

/**
 * One side replaced rows (deleted them and put its own in their place) that
 * the other side edited. Decisions: 'branch' (the draft's rows), 'main'
 * (Main's), 'both' (Main's, then the draft's); the replacing side's option
 * first. Each option carries the rows it writes, in order.
 */
export function lineReplaceEditConflict(line: LineReplaceEdit): MergeConflict {
  const { from, to, replacedBy } = line;
  const editedBy = otherSide(replacedBy);
  const one = to - from === 1;
  const where = one ? `Row ${from}` : `Rows ${from}–${to - 1}`;
  const [word, these, it] = one ? ['row', 'this row', 'it'] : ['rows', 'these rows', 'them'];
  const baseLines = Array.from({ length: to - from }, (_, i) => from + i);
  const linesOf = (side: Side): string[] =>
    side === replacedBy
      ? shownLines(side === 'main' ? line.main : line.branch, 'row', line.newLines)
      : shownLines(side === 'main' ? line.main : line.branch, 'row', line.editedLines);
  const version = (side: Side): ConflictVersion => ({
    exists: true,
    text: linesOf(side).join('\n'),
  });
  const option = (side: Side) => ({
    key: side,
    label: side === 'main' ? `Use Main’s ${word}` : `Use the draft’s ${word}`,
    lines: linesOf(side),
  });
  return {
    // the end and the replacing side are in the id for the self-check
    id: `rowreplaceedit|${line.base.name}|${from}|${to}|${replacedBy}`,
    kind: 'row-replace-edit',
    sheet: line.sheetName,
    location: `${where} (at the starting point)`,
    description: `${replacedBy === 'main' ? 'Main' : 'The draft'} replaced ${these}; ${editedBy === 'main' ? 'Main' : 'the draft'} edited ${it}.`,
    base: { exists: true, text: linesText(line.base, 'row', baseLines) },
    main: version('main'),
    branch: version('branch'),
    options: [
      option(replacedBy),
      option(editedBy),
      {
        key: 'both',
        label: `Keep both ${one ? 'rows' : 'versions'}`,
        lines: [...linesOf('main'), ...linesOf('branch')],
      },
    ],
    allowCustom: false,
  };
}

/** Where one of the other side's edits lands under each reading. */
export interface ReadingLanding {
  /** the edit, as a person reads it: its cell at the starting point and what it holds ("B4 (=A4*3)") */
  edit: string;
  /** the row (1-based, on the side read two ways) the edit goes to with its record; null where that record's row is deleted */
  follow: number | null;
  /** the row it stays on */
  stay: number | null;
  /** the column (1-based, on the side read two ways) the edit is in, and what it shows there */
  column: number;
  shown: string;
  /** a formula, as the other side has it in row `fromRow`: shown moved to the row it lands on */
  formula?: string;
  /** where the other side has it (1-based) */
  fromRow: number;
  fromColumn?: number;
  /** whether its row is one whose record the readings disagree about (an edit elsewhere in the block lands alike) */
  disputed?: boolean;
  /** its place at the starting point and on the other side, for the merge to move it */
  place?: { oldR: number; oldC: number; newR: number; newC: number };
}

/** What a landed edit shows in `row`: its formula moved there, or its value. */
function landedText(landing: ReadingLanding, row: number): string {
  return landing.formula === undefined
    ? landing.shown
    : '=' +
        displayFormula(
          offsetFormula(
            landing.formula,
            row - landing.fromRow,
            landing.column - (landing.fromColumn ?? landing.column),
          ),
        );
}

/**
 * The side's rows, each as a conflict shows a line under its own row number
 * on that side, with the other side's edits put where one reading lands them
 * and the rows its deletions take left out: what that option writes there.
 */
function landedLines(
  sheet: SheetModel,
  rows: number[],
  landed: Map<number, Map<number, string>>,
): string[] {
  const shown = rows.slice(0, REPLACE_SHOWN).map((row) => {
    const values = new Map<number, string>();
    for (const cell of cellsOnLine(sheet, 'row', row))
      if (!isEmptyCell(cell)) values.set(cell.c, cell.text ?? formatValue(cell.value, cell.numFmt));
    for (const [column, text] of landed.get(row) ?? []) values.set(column, text);
    const parts = [...values].toSorted(([a], [b]) => a - b).slice(0, LINE_SUMMARY_VALUES);
    return `Row ${row}: ${parts.map(([, text]) => text).join(' · ') || '(empty)'}`;
  });
  if (rows.length > REPLACE_SHOWN) shown.push(`… and ${rows.length - REPLACE_SHOWN} more`);
  return shown;
}

export interface RowReading {
  /** the merged sheet's name */
  sheetName: string;
  base: SheetModel;
  /** the side read two ways, and its sheet */
  side: Side;
  sideSheet: SheetModel;
  /** the other side's sheet, which edited the disputed rows */
  otherSheet: SheetModel;
  dispute: RowDispute;
  /** the disputed rows (1-based, at the starting point) the other side edited */
  edited: number[];
  /** where each of the other side's typed cells in the block lands, follow and stay */
  landings: ReadingLanding[];
  /** the side's rows (1-based) the block covers under either reading */
  sideRows: number[];
  /** the other side's rows (1-based) holding the block's rows */
  otherRows: number[];
  /** the disputed block's rows (1-based, at the starting point) the other side deleted */
  deleted: number[];
  /** the side's rows those deletions take, under each reading */
  removed: { follow: number[]; stay: number[] };
}

const constant = (sheet: SheetModel, r: number, c: number): string | undefined => {
  const cell = sheet.cells[`${r}:${c}`];
  return cell && !cell.formula && !isEmptyCell(cell) ? String(cell.value) : undefined;
};

/**
 * The two readings of a shift as a person would say them (the fifteenth
 * review: a ledger roll reads "dropped the first entry and added one at the
 * end, or moved these amounts up a row"): the entry dropped at one end and
 * added at the other, and the one column whose values moved, by its header;
 * otherwise the rows deleted and added, and the rows typed over.
 */
function shiftWords(
  reading: RowReading,
  span: number[],
  renumbered: boolean,
): { follow: string; stay: string } {
  const { dispute, base, sideSheet } = reading;
  const sideRows = reading.sideRows.length === span.length ? reading.sideRows : span;
  const was = (rows: number[]) => `${renumbered ? 'what was ' : ''}${rowsWord(rows)}`;
  const [deleted, added] = [dispute.deleted, dispute.added];
  const one = deleted.length === 1 && added.length === 1;
  const up = one && deleted[0] === span[0] && added[0] === sideRows.at(-1);
  const down = one && added[0] === sideRows[0] && deleted[0] === span.at(-1);
  const follow = up
    ? `dropped the first entry (${was(deleted)}) and added one at the end (${rowsWord(added)})`
    : down
      ? `added an entry at the top (${rowsWord(added)}) and dropped the last (${was(deleted)})`
      : `deleted ${was(deleted)} and added ${rowsWord(added)}`;
  // read in place, the columns whose typed values differ (formulas read from their own rows aside)
  const width = Math.max(base.colCount, sideSheet.colCount);
  const columns: number[] = [];
  for (let c = 1; c <= width; c++)
    if (span.some((r, i) => constant(base, r, c) !== constant(sideSheet, sideRows[i], c)))
      columns.push(c);
  if ((up || down) && columns.length === 1) {
    const header = base.cells[`${span[0] - 1}:${columns[0]}`];
    const name =
      header && !header.formula && typeof header.value === 'string' && header.value.trim()
        ? `the ${header.value.trim()} values`
        : `the values in column ${colToLetters(columns[0])}`;
    return { follow, stay: `moved ${name} ${up ? 'up' : 'down'} a row` };
  }
  return { follow, stay: `typed new values into ${rowsWord(sideRows)}` };
}

/** "row 4", "rows 2 and 3", "rows 2–6". */
function rowsWord(rows: number[]): string {
  if (rows.length === 1) return `row ${rows[0]}`;
  const run = rows.every((row, i) => i === 0 || row === rows[i - 1] + 1);
  if (run && rows.length > 2) return `rows ${rows[0]}–${rows[rows.length - 1]}`;
  return `rows ${rows.slice(0, -1).join(', ')} and ${rows[rows.length - 1]}`;
}

/** The decision a two-readings conflict falls back to: the reading the merge chose. */
export const READING_CHOSEN = { shift: 'follow', names: 'stay' } as const;
/** The decision that compares the side again with the other reading's pairing. */
export const READING_OTHER = { shift: 'stay', names: 'follow' } as const;

/** Most edits an option's label names one by one. */
const LANDINGS_NAMED = 3;

/**
 * One side's change reads two ways about equally (readings.ts), and the other
 * side edited a row whose record differs between them: which was meant is
 * asked, not guessed. Decisions: 'follow' (the edit goes with its record:
 * rows deleted and added, or records moved with their names) or 'stay' (it
 * stays on its row: values typed over, or names corrected in place). Each
 * option's label says where the edit lands: which row, holding what.
 */
export function rowReadingConflict(reading: RowReading): MergeConflict {
  const { dispute, side, sideSheet } = reading;
  const [first, last] = dispute.span;
  const span = Array.from({ length: last - first + 1 }, (_, i) => first + i);
  const editor = otherSide(side);
  // in the side's own row numbers (the fifteenth review): a row it deleted is named by where it
  // was, said so where rows above it were added or deleted
  const renumbered = reading.sideRows.length > 0 && reading.sideRows[0] !== span[0];
  const read =
    dispute.reading === 'shift'
      ? shiftWords(reading, span, renumbered)
      : { follow: 'moved those records', stay: `corrected the names in ${rowsWord(dispute.rows)}` };
  const where = (key: 'follow' | 'stay'): string => {
    const landings = reading.landings.filter((landing) => landing.disputed !== false);
    const named = landings.slice(0, LANDINGS_NAMED).map((landing) => {
      const row = landing[key];
      if (row === null)
        return `${landing.edit} goes with its row, which ${sideObject(side)} deleted`;
      const holding = lineSummary(sideSheet, 'row', row);
      if (key === 'stay') return `${landing.edit} stays on row ${row}, which now holds ${holding}`;
      return `${landing.edit} goes to row ${row}, with its record (${holding})`;
    });
    // a row the other side deleted takes the side's row its reading pairs with it
    const deletions = reading.deleted.map((row, i) => {
      const gone = reading.removed[key][i];
      return gone === undefined
        ? `deletion of row ${row} takes no row of ${sideObject(side)}`
        : `deletion of row ${row} takes row ${gone} (${lineSummary(sideSheet, 'row', gone)})`;
    });
    const more = landings.length - named.length;
    return [...named, ...deletions].join('; ') + (more > 0 ? `; and ${more} more` : '');
  };
  const label = (key: 'follow' | 'stay'): string =>
    `${sideSubject(side)} ${read[key]}: ${sideOwner(editor)}’s ${where(key)}`;
  const chosen = READING_CHOSEN[dispute.reading];
  const other = READING_OTHER[dispute.reading];
  // what each option writes in those rows: the side's rows, the edits where it lands them
  const linesOf = (key: 'follow' | 'stay'): string[] => {
    const landed = new Map<number, Map<number, string>>();
    for (const landing of reading.landings) {
      const row = landing[key];
      if (row === null) continue;
      if (!landed.has(row)) landed.set(row, new Map());
      landed.get(row)?.set(landing.column, landedText(landing, row));
    }
    const removed = new Set(reading.removed[key]);
    return landedLines(
      sideSheet,
      reading.sideRows.filter((row) => !removed.has(row)),
      landed,
    );
  };
  return {
    id: `rowreading|${reading.base.name}|${first}|${last}|${side}|${dispute.reading}`,
    kind: 'row-reading',
    sheet: reading.sheetName,
    location: `${rowsWord(span).replace(/^r/, 'R')} (at the starting point)`,
    description: `${sideSubject(side)} either ${read[READING_CHOSEN[dispute.reading]]} or ${read[READING_OTHER[dispute.reading]]}; ${sideObject(editor)} changed ${rowsWord(reading.edited)}.`,
    base: { exists: true, text: linesText(reading.base, 'row', span) },
    // each side's own rows for the block, by its own row numbers
    main: {
      exists: true,
      text:
        side === 'main'
          ? linesText(sideSheet, 'row', reading.sideRows)
          : linesText(reading.otherSheet, 'row', reading.otherRows),
    },
    branch: {
      exists: true,
      text:
        side === 'branch'
          ? linesText(sideSheet, 'row', reading.sideRows)
          : linesText(reading.otherSheet, 'row', reading.otherRows),
    },
    // the reading the merge chose first; each lists the rows as it writes them
    options: [chosen, other].map((key) => ({ key, label: label(key), lines: linesOf(key) })),
    allowCustom: false,
  };
}

/**
 * A record one side deleted and the other moved and edited (the sixteenth
 * review, must 1): deleted, or kept where the mover put it, with its edits.
 * Keyed as a row deleted and edited is, by its row at the starting point.
 */
export function rowMovedDeletedConflict(move: {
  sheetName: string;
  base: SheetModel;
  baseRow: number;
  deletedBy: Side;
  mover: SheetModel;
  moverRow: number;
  label?: string;
}): MergeConflict {
  const { deletedBy, baseRow, moverRow } = move;
  const mover = otherSide(deletedBy);
  const named = move.label ? ` (“${move.label}”)` : '';
  const moved: ConflictVersion = { exists: true, text: lineSummary(move.mover, 'row', moverRow) };
  const gone: ConflictVersion = { exists: false, text: 'Row deleted' };
  return {
    id: `row|${move.base.name}|${baseRow}`,
    kind: 'row-delete-edit',
    sheet: move.sheetName,
    location: `Row ${baseRow} (at the starting point)`,
    ...(move.label ? { label: move.label } : {}),
    description: `${sideSubject(deletedBy)} deleted this row${named}, but ${sideObject(mover)} moved it to row ${moverRow} and edited it.`,
    base: { exists: true, text: lineSummary(move.base, 'row', baseRow) },
    main: mover === 'main' ? moved : gone,
    branch: mover === 'branch' ? moved : gone,
    options: [
      { key: 'delete', label: 'Delete the row' },
      {
        key: 'keep',
        label: `Keep the row with ${sideOwner(mover)}’s edits, at ${sideOwner(mover)}’s row ${moverRow}`,
      },
    ],
    allowCustom: false,
  };
}

/** A side's order of rows, a line each. */
function orderLines(side: { sheet: SheetModel; rows: number[] }): string[] {
  return side.rows.map((row) => lineSummary(side.sheet, 'row', row));
}

/** A side's order of rows, each by its label (its first value), in the order the side has them. */
function orderShown(side: { sheet: SheetModel; rows: number[] }): ConflictVersion {
  const labels = side.rows.map((row) =>
    cellsOnLine(side.sheet, 'row', row).find((cell) => !isEmptyCell(cell)),
  );
  const named = labels.map((cell) =>
    cell ? (cell.text ?? formatValue(cell.value, cell.numFmt)) : '(empty)',
  );
  const most = LINE_SUMMARY_VALUES * 2;
  return {
    exists: true,
    text: `Rows ${side.rows[0]}–${side.rows.at(-1)}: ${named.slice(0, most).join(', ')}${named.length > most ? ', …' : ''}`,
  };
}

/**
 * Both sides put the rows of one sheet in different orders (two sorts, or
 * one record moved to two places): one side's order, never a record twice
 * (the sixteenth review, must 1). Each option lists the rows in the order it
 * writes them.
 */
export function rowOrderConflict(order: {
  sheetName: string;
  base: SheetModel;
  main: { sheet: SheetModel; rows: number[] };
  branch: { sheet: SheetModel; rows: number[] };
}): MergeConflict {
  return {
    id: `item|rows|${order.base.name}`,
    kind: 'item',
    sheet: order.sheetName,
    location: 'The order of the rows',
    description: `Main and this draft both moved rows of this sheet, into different orders. The merge keeps one order, so no row appears twice.`,
    base: { exists: true, text: 'The rows in their starting order' },
    main: orderShown(order.main),
    branch: orderShown(order.branch),
    options: [
      { key: 'main', label: 'Keep Main’s order', lines: orderLines(order.main) },
      { key: 'branch', label: 'Keep the draft’s order', lines: orderLines(order.branch) },
    ],
    allowCustom: false,
  };
}

/** Both sides added a record of one key, with different values (the eighteenth review, should 10). */
export interface RowAddAdd {
  /** the merged sheet's name */
  sheetName: string;
  base: SheetModel;
  main: SheetModel;
  branch: SheetModel;
  /** each side's added row (1-based, on that side) */
  mainLine: number;
  branchLine: number;
  /** the key as a person reads it, and as the record check tokens it */
  keyText: string;
  keyToken: string;
}

/**
 * Both sides added a row under the same key, holding different values.
 * Decisions: 'main' (Main's row), 'branch' (the draft's), 'both' (both rows,
 * Main's first: two records that share a key). Each option carries the rows
 * it writes. Asked under the kind of a replace against an edit, whose three
 * options these are.
 */
/**
 * One side changed a record's key to one the other side gave a row it added
 * (the twenty-third review, minor 6): the key would stand twice. Kept is the
 * renamed record; the question is whether the added row goes too. The id is
 * `rowAddAddConflict`'s, so the self-check and the record check read the
 * decision alike: the renamer's side wins, or both stay.
 */
export function keyRenamedOntoAddedConflict(
  line: RowAddAdd & { renamedBy: 'main' | 'branch' },
): MergeConflict {
  const mainRow = lineSummary(line.main, 'row', line.mainLine);
  const branchRow = lineSummary(line.branch, 'row', line.branchLine);
  const renamer = line.renamedBy === 'main' ? 'Main' : 'this draft';
  const adder = line.renamedBy === 'main' ? 'this draft' : 'Main';
  const renamedRow = line.renamedBy === 'main' ? mainRow : branchRow;
  return {
    id: `rowaddadd|${line.base.name}|${line.mainLine}|${line.branchLine}|${line.keyToken}`,
    kind: 'row-replace-edit',
    sheet: line.sheetName,
    location: `The record “${line.keyText}”`,
    description: `${renamer[0].toUpperCase()}${renamer.slice(1)} changed a record’s key to “${line.keyText}”, and ${adder} added a row with that key.`,
    base: { exists: false, text: '' },
    main: { exists: true, text: mainRow },
    branch: { exists: true, text: branchRow },
    options: [
      {
        key: line.renamedBy,
        label: `Keep only the renamed record`,
        lines: [renamedRow],
      },
      { key: 'both', label: 'Keep both rows', lines: [mainRow, branchRow] },
    ],
    allowCustom: false,
  };
}

export function rowAddAddConflict(line: RowAddAdd): MergeConflict {
  const mainRow = lineSummary(line.main, 'row', line.mainLine);
  const branchRow = lineSummary(line.branch, 'row', line.branchLine);
  return {
    // the rows and the key are in the id for the self-check and the record check
    id: `rowaddadd|${line.base.name}|${line.mainLine}|${line.branchLine}|${line.keyToken}`,
    kind: 'row-replace-edit',
    sheet: line.sheetName,
    location: `The record “${line.keyText}” (added by both)`,
    description: `Main and this draft both added the record “${line.keyText}”, with different values.`,
    base: { exists: false, text: '' },
    main: { exists: true, text: mainRow },
    branch: { exists: true, text: branchRow },
    options: [
      { key: 'main', label: 'Use Main’s row', lines: [mainRow] },
      { key: 'branch', label: 'Use the draft’s row', lines: [branchRow] },
      { key: 'both', label: 'Keep both rows', lines: [mainRow, branchRow] },
    ],
    allowCustom: false,
  };
}
