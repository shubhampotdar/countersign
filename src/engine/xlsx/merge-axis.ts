/**
 * Merging the rows (or columns) of one sheet: which lines the result has, in
 * which order, and where each came from.
 *
 * Lines inserted by either side go into the gap between the same two lines of
 * the starting point, Main's first; a line both sides inserted with the same
 * content appears once. A line one side deleted is dropped unless the other
 * side edited it, which is a conflict. Lines added past the starting point's
 * last line are placed where each side put them (`appendedLines`).
 */
import type { AlignPair } from '../common/align';
import { colToLetters } from './a1';
import type { ConflictLog } from '../common/conflicts';
import {
  lineCutsSpanConflict,
  lineDeleteEditConflict,
  lineReplaceConflict,
  lineReplaceEditConflict,
  keyRenamedOntoAddedConflict,
  rowAddAddConflict,
  type Axis,
  type Span,
} from './conflicts';
import { canonicalFormula } from './formula';
import { colLabel, rowLabel } from './labels';
import type { Origin, Side, SourceSide } from './plan';
import { cellsOnLine, lineHolds, type SheetModel } from './types';
import { valueToString } from './values';

/** Joins the cells of a line into one comparable string. */
const LINE_SEPARATOR = '\u0001';
/** Separates a cell's position from its content in that string. */
const POSITION_SEPARATOR = '\u0002';

export interface AxisMergeInput {
  axis: Axis;
  /** the merged sheet's name */
  sheetName: string;
  base: SheetModel;
  main: SheetModel;
  branch: SheetModel;
  /** alignment of the starting point's lines with each side's */
  mainPairs: AlignPair[];
  branchPairs: AlignPair[];
  /** lines of the starting point (1-based) whose content each side edited */
  editedByMain: Set<number>;
  editedByBranch: Set<number>;
  /**
   * For the columns: each side's last row holding a row of the starting
   * point's. A cell below it is in a row that side appended, which the rows'
   * merge places (a cell past the end both ways moves one way only).
   */
  endAcross?: { main: number; branch: number };
  /** each side's array formulas and data tables, as the starting point's lines they cover */
  spansOfMain?: Span[];
  spansOfBranch?: Span[];
  /**
   * Lines a side added that the merge leaves out (1-based, on that side): the
   * copy of a record the side moved, where the record was deleted on the other
   * side or stands where the other side put it (moves.ts).
   */
  dropped?: Partial<Record<Side, ReadonlySet<number>>>;
  /**
   * Lines of the starting point a side deleted that the merge keeps, as the
   * other side has them: where that side's move of the record was undone
   * (moves.ts). The line comes from the other side alone.
   */
  kept?: Partial<Record<Side, ReadonlySet<number>>>;
  /**
   * Lines a side added that are its moved copy of a record (side line ->
   * the record's line of the starting point). Where the record's own line is
   * in the merge after all (a decision kept it where it was), the copy is left
   * out, so no record appears twice, and the record's own line takes its content
   * from the copy; the result names the lines left out.
   */
  copies?: Partial<Record<Side, ReadonlyMap<number, number>>>;
}

/** A side's position of a line, undefined where it has none (deleted, or kept without it: `KEPT_WITHOUT`). */
const sourced = (position: number): number | undefined => (position > 0 ? position : undefined);

/** A line a side deleted and the merge keeps from the other side: present, with no line of this side's. */
const KEPT_WITHOUT = -1;

/** A line whose deletion would cut an array formula or a data table, and whose it is. */
type Cuts = Map<number, { span: Span; owner: Side }>;

/** The lines one side deleted from a span of the other's, where it did not delete the whole span. */
function cutLines(input: AxisMergeInput, main: SideLayout, branch: SideLayout): Cuts {
  const cuts: Cuts = new Map();
  const sides: Array<[Side, Span[] | undefined, SideLayout]> = [
    ['main', input.spansOfMain, branch],
    ['branch', input.spansOfBranch, main],
  ];
  for (const [owner, spans, deleter] of sides)
    for (const span of spans ?? []) {
      const deleted = span.lines.filter((line) => !deleter.positionOf[line]);
      if (deleted.length && deleted.length < span.lines.length)
        for (const line of deleted) cuts.set(line, { span, owner });
    }
  return cuts;
}

export interface AxisMergeResult {
  origins: Origin[];
  inserted: number;
  deleted: number;
  /** what the merge did with lines both sides added past the end, when it moved one side's */
  notices?: string[];
  /**
   * a side's lines left out because the record is in the merge already: moved
   * copies whose record's own line is in it (`copies`), and a row the draft
   * added that holds what a row Main added elsewhere holds (`sameKeyAddedApart`)
   */
  copiesLeftOut?: Array<{ side: Side; line: number }>;
  /** lines of the starting point kept because a decision left out their moved copy (`copies`) */
  recordsRestored?: number[];
}

/** Leaves out each moved copy whose record's own line is in the merge (`AxisMergeInput.copies`). */
function oneCopy(
  origins: Origin[],
  copies: AxisMergeInput['copies'],
  layouts: Record<Side, SideLayout>,
): { origins: Origin[]; leftOut: Array<{ side: Side; line: number }>; restored: number[] } {
  const leftOut: Array<{ side: Side; line: number }> = [];
  const restored: number[] = [];
  if (!copies?.main?.size && !copies?.branch?.size) return { origins, leftOut, restored };
  const present = new Map(
    origins.flatMap((origin) =>
      origin.base === undefined ? [] : [[origin.base, origin] as const],
    ),
  );
  const kept = origins.filter((origin) => {
    if (origin.base !== undefined) return true;
    for (const side of ['main', 'branch'] as const) {
      const line = origin[side];
      const record = line === undefined ? undefined : copies[side]?.get(line);
      if (line === undefined || record === undefined || !present.has(record)) continue;
      // a line both added holds the other side's too: keep it unless that is a copy left out as well
      const other = side === 'main' ? origin.branch : origin.main;
      if (other !== undefined) continue;
      leftOut.push({ side, line });
      // the record stands where its own line is, with the copy's content: the side's edits of it, and
      // the other side's carried onto it (merge.ts movesCarried)
      const own = present.get(record);
      if (own && own[side] === undefined) own[side] = line;
      return false;
    }
    return true;
  });
  // a record whose copy a decision left out (a block of rows taken from the other side), and whose
  // own line went with the move: its own line stays, as the other side has it, with the copy's content
  const copied = new Set<number>();
  for (const origin of kept)
    for (const side of ['main', 'branch'] as const) {
      const line = origin[side];
      const record =
        line === undefined || origin.base !== undefined ? undefined : copies[side]?.get(line);
      if (record !== undefined) copied.add(record);
    }
  for (const side of ['main', 'branch'] as const)
    for (const [line, record] of copies[side] ?? []) {
      const otherSide: Side = side === 'main' ? 'branch' : 'main';
      const there = layouts[otherSide].positionOf[record] ?? 0;
      if (present.has(record) || copied.has(record) || there <= 0) continue;
      const origin: Origin = { base: record, [otherSide]: there, [side]: line };
      const at = kept.findIndex((one) => one.base !== undefined && one.base > record);
      kept.splice(at < 0 ? kept.length : at, 0, origin);
      present.set(record, origin);
      restored.push(record);
    }
  return { origins: kept, leftOut, restored };
}

/** One side's lines seen from the starting point. */
interface SideLayout {
  /** base position -> this side's position (0 when this side deleted the line) */
  positionOf: number[];
  /** base position of the line that follows the gap -> lines this side inserted there, in order */
  insertedBefore: Map<number, number[]>;
}

function sideLayout(
  pairs: AlignPair[],
  baseLength: number,
  dropped?: ReadonlySet<number>,
  kept?: ReadonlySet<number>,
): SideLayout {
  const positionOf = Array.from({ length: baseLength + 2 }, () => 0);
  const insertedBefore = new Map<number, number[]>();
  let nextBase = baseLength + 1;
  for (let i = pairs.length - 1; i >= 0; i--) {
    const pair = pairs[i];
    if (pair.a !== null) {
      nextBase = pair.a + 1;
      if (pair.b !== null) positionOf[pair.a + 1] = pair.b + 1;
      else if (kept?.has(pair.a + 1)) positionOf[pair.a + 1] = KEPT_WITHOUT;
    } else if (!dropped?.has(pair.b + 1)) {
      // collected backwards and reversed once below: adding at the front would copy the list each time
      const list = insertedBefore.get(nextBase);
      if (list) list.push(pair.b + 1);
      else insertedBefore.set(nextBase, [pair.b + 1]);
    }
  }
  for (const list of insertedBefore.values()) list.reverse();
  return { positionOf, insertedBefore };
}

/**
 * A line's content as one string, to recognise the same line inserted on both
 * sides: each cell with content, with its position along the line. Two lines
 * give the same string exactly when every position holds the same content.
 * Built from the line's cells, never from its positions: a row reaching column
 * XFD has 16,384.
 */
function lineText(sheet: SheetModel, axis: Axis, index: number): string {
  const parts: string[] = [];
  for (const cell of cellsOnLine(sheet, axis, index)) {
    const text = cell.formula ? '=' + canonicalFormula(cell.formula) : valueToString(cell.value);
    if (text) parts.push(`${axis === 'row' ? cell.c : cell.r}${POSITION_SEPARATOR}${text}`);
  }
  return parts.join(LINE_SEPARATOR);
}

/** A line's cells with content up to `end` along it, by their position: what each shows, to compare. */
function lineCells(
  sheet: SheetModel,
  axis: Axis,
  index: number,
  end = Infinity,
): Map<number, string> {
  const out = new Map<number, string>();
  for (const cell of cellsOnLine(sheet, axis, index)) {
    const at = axis === 'row' ? cell.c : cell.r;
    const text = cell.formula ? '=' + canonicalFormula(cell.formula) : valueToString(cell.value);
    if (text && at <= end) out.set(at, text);
  }
  return out;
}

/**
 * The lines both sides added past the starting point's last line, placed
 * where each side put them (the ninth review, item 4): a side's line is at
 * the same distance past the end as on that side, so a cell typed below the
 * data moves nothing the other side appended, and a line both added at the
 * same place is one line holding both sides' cells. An empty line is never
 * an appended line: it only keeps the distance. When both wrote the same
 * cells of a line differently (two people each adding a record there), both
 * are kept: Main's where Main put them, then the draft's lines from its
 * first with content, after Main's last (a line Main added alike at the same
 * place is that one line, and the draft's close up), and a notice says so.
 */
function appendedLines(
  input: AxisMergeInput,
  mainLines: number[],
  branchLines: number[],
  firstLine: number,
  notices: string[],
): Origin[] {
  const cellsOf = (sheet: SheetModel, lines: number[], end?: number) =>
    lines.map((line) => lineCells(sheet, input.axis, line, end));
  const mainCells = cellsOf(input.main, mainLines, input.endAcross?.main);
  const branchCells = cellsOf(input.branch, branchLines, input.endAcross?.branch);
  const clashes = (k: number): boolean => {
    const ours = mainCells[k];
    const theirs = branchCells[k];
    if (!ours?.size || !theirs?.size) return false;
    for (const [at, text] of ours) if (theirs.has(at) && theirs.get(at) !== text) return true;
    return false;
  };
  const length = Math.max(mainLines.length, branchLines.length);
  const clash = Array.from({ length }, (_, k) => k).some(clashes);
  // a record a side moved (a sort) is no line it added: where only such lines meet the other
  // side's, the other side's go after them, as added after the sorted records (the eighteenth
  // review, minor 11), and nothing is said of both adding rows
  const copy = (side: Side, line: number | undefined) =>
    line !== undefined && !!input.copies?.[side]?.has(line);
  const added = Array.from({ length }, (_, k) => k).some(
    (k) => clashes(k) && !copy('main', mainLines[k]) && !copy('branch', branchLines[k]),
  );
  // a line with content on either side is part of the run (an empty one only keeps the distance)
  const flagged = (origin: Origin): Origin => {
    const has = (side: SourceSide, sheet: SheetModel) =>
      origin[side] !== undefined && lineHolds(sheet, input.axis, origin[side]);
    return has('main', input.main) || has('branch', input.branch)
      ? { ...origin, appended: true }
      : origin;
  };
  if (!clash)
    return Array.from({ length }, (_, k) =>
      flagged({
        ...(k < mainLines.length ? { main: mainLines[k] } : {}),
        ...(k < branchLines.length ? { branch: branchLines[k] } : {}),
      }),
    );
  // the draft's lines from its first with content, but for those Main added alike at the same
  // place (one line, as (d)), closed up
  const whole = cellsOf(input.branch, branchLines);
  const twin = (k: number): boolean =>
    k < branchLines.length &&
    k < mainLines.length &&
    whole[k].size > 0 &&
    lineText(input.main, input.axis, mainLines[k]) ===
      lineText(input.branch, input.axis, branchLines[k]);
  const kept = branchLines.map((_, k) => k).filter((k) => !twin(k));
  const first = kept.findIndex((k) => whole[k].size > 0);
  const theirs = kept.slice(first).map((k) => ({ branch: branchLines[k] }));
  const from = firstLine + mainLines.length;
  const to = from + theirs.length - 1;
  const word = input.axis === 'row' ? 'rows' : 'columns';
  const name = (line: number) => (input.axis === 'row' ? String(line) : colToLetters(line));
  const where =
    from === to
      ? `${input.axis === 'row' ? 'row' : 'column'} ${name(from)}`
      : `${word} ${name(from)} to ${name(to)}`;
  if (added)
    notices.push(
      `Main and this draft both added ${word} past the end of ${input.sheetName}, writing the same cells differently: both are kept, Main’s where Main put them and the draft’s after them (${where}).`,
    );
  // a twin pairs with Main's line: one line, from both
  const ours = mainLines.map((line, k) =>
    twin(k) ? { main: line, branch: branchLines[k] } : { main: line },
  );
  return [...ours, ...theirs].map(flagged);
}

/** Whether a row holds at least two cells with content: a record, not a word typed below the data. */
function isRecordLine(sheet: SheetModel, line: number): boolean {
  return (
    cellsOnLine(sheet, 'row', line).filter((cell) => cell.formula || valueToString(cell.value))
      .length >= 2
  );
}

/** Fewest records a column must key, with no value twice, to be read as the sheet's key. */
const FEWEST_KEYED = 3;

const keyColumns = new WeakMap<SheetModel, number | null>();

/**
 * The column that keys the starting point's records: the first of its first
 * columns whose every record holds text, none twice (an ID, a name); null
 * when none does. The row above the first record is its header.
 */
function keyColumnOf(sheet: SheetModel): number | null {
  const known = keyColumns.get(sheet);
  if (known !== undefined) return known;
  let found: number | null = null;
  const first = Array.from({ length: sheet.rowCount }, (_, i) => i + 1).find((r) =>
    lineHolds(sheet, 'row', r),
  );
  if (first !== undefined)
    for (let c = 1; c <= Math.min(sheet.colCount, 3) && found === null; c++) {
      const seen = new Set<string>();
      let ok = true;
      for (let r = first + 1; r <= sheet.rowCount && ok; r++) {
        if (!lineHolds(sheet, 'row', r)) continue;
        const cell = sheet.cells[`${r}:${c}`];
        // a key is text (an ID, a name): a column of numbers is amounts, which repeat by chance
        const text =
          cell && !cell.formula && typeof cell.value === 'string' ? cell.value.trim() : '';
        if (!text || seen.has(text)) ok = false;
        else seen.add(text);
      }
      if (ok && seen.size >= FEWEST_KEYED) found = c;
    }
  keyColumns.set(sheet, found);
  return found;
}

/**
 * Rows both sides added under one key, holding different values (the
 * eighteenth review, should 10): asked, Main's, the draft's, or both. The
 * rows a decision leaves out are taken out of the lines to place.
 */
function sameKeyAdded(
  input: AxisMergeInput,
  mainLines: number[],
  branchLines: number[],
  log: ConflictLog,
): { mainLines: number[]; branchLines: number[] } {
  if (input.axis !== 'row' || !mainLines.length || !branchLines.length)
    return { mainLines, branchLines };
  const key = keyColumnOf(input.base);
  if (key === null) return { mainLines, branchLines };
  const keyOf = (sheet: SheetModel, line: number) => {
    const cell = sheet.cells[`${line}:${key}`];
    if (!cell || cell.formula || typeof cell.value !== 'string' || !cell.value.trim())
      return undefined;
    return { text: valueToString(cell.value), token: `${typeof cell.value}${String(cell.value)}` };
  };
  const dropped = { main: new Set<number>(), branch: new Set<number>() };
  // a record a side moved (a sort) is no line it added: only lines both sides added can clash
  // (the twenty-third review, should 3)
  const copy = (side: Side, line: number) => !!input.copies?.[side]?.has(line);
  for (const mainLine of mainLines) {
    if (copy('main', mainLine)) continue;
    const ours = keyOf(input.main, mainLine);
    if (!ours) continue;
    const branchLine = branchLines.find(
      (line) =>
        !dropped.branch.has(line) &&
        !copy('branch', line) &&
        keyOf(input.branch, line)?.token === ours.token,
    );
    if (branchLine === undefined) continue;
    // a record holds more than its key on both sides: a word typed below the data is no record
    if (!isRecordLine(input.main, mainLine) || !isRecordLine(input.branch, branchLine)) continue;
    // different values: a column both wrote differently (the same row added twice is one row,
    // and rows that fill different columns are one record, as insertedLines and appendedLines have them)
    const mainCells = lineCells(input.main, 'row', mainLine);
    const branchCells = lineCells(input.branch, 'row', branchLine);
    if (![...mainCells].some(([at, text]) => branchCells.has(at) && branchCells.get(at) !== text))
      continue;
    const choice = log.decide(
      rowAddAddConflict({
        sheetName: input.sheetName,
        base: input.base,
        main: input.main,
        branch: input.branch,
        mainLine,
        branchLine,
        keyText: ours.text,
        keyToken: ours.token,
      }),
      'both',
    );
    if (choice === 'main') dropped.branch.add(branchLine);
    else if (choice === 'branch') dropped.main.add(mainLine);
  }
  return {
    mainLines: mainLines.filter((line) => !dropped.main.has(line)),
    branchLines: branchLines.filter((line) => !dropped.branch.has(line)),
  };
}

/**
 * Rows both sides added under one key, in different gaps (the twenty-third
 * review, should 4): one record, so it is in the merge once. Rows that hold
 * the same are one row, Main's, where Main put it; rows that differ are
 * asked as `sameKeyAdded` asks rows added in one gap. The lines a decision
 * leaves out are taken out of the side's inserted lines.
 */
function sameKeyAddedApart(
  input: AxisMergeInput,
  main: SideLayout,
  branch: SideLayout,
  log: ConflictLog,
): Array<{ side: Side; line: number }> {
  const folded: Array<{ side: Side; line: number }> = [];
  if (input.axis !== 'row' || (!main.insertedBefore.size && !branch.insertedBefore.size))
    return folded;
  const key = keyColumnOf(input.base);
  if (key === null) return folded;
  const tokenOf = (sheet: SheetModel, line: number) => {
    const cell = sheet.cells[`${line}:${key}`];
    if (!cell || cell.formula || typeof cell.value !== 'string' || !cell.value.trim())
      return undefined;
    return { text: valueToString(cell.value), token: `${typeof cell.value}${String(cell.value)}` };
  };
  const copy = (side: Side, line: number) => !!input.copies?.[side]?.has(line);
  // the draft's added lines by key, with the gap each is in
  const branchByKey = new Map<string, { line: number; gap: number }>();
  for (const [gap, lines] of branch.insertedBefore)
    for (const line of lines) {
      if (copy('branch', line) || !isRecordLine(input.branch, line)) continue;
      const found = tokenOf(input.branch, line);
      if (found) branchByKey.set(found.token, { line, gap });
    }
  const drop = { main: new Set<number>(), branch: new Set<number>() };
  for (const [gap, lines] of main.insertedBefore)
    for (const mainLine of lines) {
      if (copy('main', mainLine) || !isRecordLine(input.main, mainLine)) continue;
      const ours = tokenOf(input.main, mainLine);
      const theirs = ours && branchByKey.get(ours.token);
      // added in one gap: `sameKeyAdded` and `insertedLines` have them
      if (!ours || !theirs || theirs.gap === gap) continue;
      const mainCells = lineCells(input.main, 'row', mainLine);
      const branchCells = lineCells(input.branch, 'row', theirs.line);
      const same =
        mainCells.size === branchCells.size &&
        [...mainCells].every(([at, text]) => branchCells.get(at) === text);
      if (same) {
        drop.branch.add(theirs.line);
        folded.push({ side: 'branch', line: theirs.line });
        continue;
      }
      const choice = log.decide(
        rowAddAddConflict({
          sheetName: input.sheetName,
          base: input.base,
          main: input.main,
          branch: input.branch,
          mainLine,
          branchLine: theirs.line,
          keyText: ours.text,
          keyToken: ours.token,
        }),
        'both',
      );
      if (choice === 'main') drop.branch.add(theirs.line);
      else if (choice === 'branch') drop.main.add(mainLine);
    }
  // a key one side gave a record of the starting point, which the other side gave a row it added
  // (the twenty-third review, minor 6): asked, the renamed record kept either way
  for (const renamedBy of ['main', 'branch'] as const) {
    const renamer = renamedBy === 'main' ? main : branch;
    const renamerSheet = renamedBy === 'main' ? input.main : input.branch;
    const adderSide: Side = renamedBy === 'main' ? 'branch' : 'main';
    const adder = adderSide === 'main' ? main : branch;
    const adderSheet = adderSide === 'main' ? input.main : input.branch;
    const renamed = new Map<string, { line: number; text: string }>();
    for (let at = 1; at < renamer.positionOf.length; at++) {
      const line = renamer.positionOf[at];
      if (!(line > 0)) continue;
      const now = tokenOf(renamerSheet, line);
      if (now && now.token !== tokenOf(input.base, at)?.token)
        renamed.set(now.token, { line, text: now.text });
    }
    if (!renamed.size) continue;
    for (const lines of adder.insertedBefore.values())
      for (const line of lines) {
        if (drop[adderSide].has(line) || copy(adderSide, line) || !isRecordLine(adderSheet, line))
          continue;
        const added = tokenOf(adderSheet, line);
        const record = added && renamed.get(added.token);
        if (!added || !record) continue;
        const choice = log.decide(
          keyRenamedOntoAddedConflict({
            sheetName: input.sheetName,
            base: input.base,
            main: input.main,
            branch: input.branch,
            mainLine: renamedBy === 'main' ? record.line : line,
            branchLine: renamedBy === 'main' ? line : record.line,
            keyText: added.text,
            keyToken: added.token,
            renamedBy,
          }),
          'both',
        );
        if (choice === renamedBy) drop[adderSide].add(line);
      }
  }
  for (const side of ['main', 'branch'] as const) {
    if (!drop[side].size) continue;
    const layout = side === 'main' ? main : branch;
    for (const [gap, lines] of layout.insertedBefore) {
      const left = lines.filter((line) => !drop[side].has(line));
      if (left.length) layout.insertedBefore.set(gap, left);
      else layout.insertedBefore.delete(gap);
    }
  }
  return folded;
}

/** The lines both sides inserted into one gap, Main's first, with lines inserted twice paired up. */
function insertedLines(
  input: AxisMergeInput,
  mainLines: number[],
  branchLines: number[],
): Origin[] {
  const out: Origin[] = [];
  const pairedBranchLines = new Set<number>();
  // the draft's lines by content, each list in the draft's order: a line pairs with the first unpaired twin
  const branchByText = new Map<string, number[]>();
  for (const branchLine of branchLines) {
    const text = lineText(input.branch, input.axis, branchLine);
    const twins = branchByText.get(text);
    if (twins) twins.push(branchLine);
    else branchByText.set(text, [branchLine]);
  }
  for (const mainLine of mainLines) {
    const twin = branchByText.get(lineText(input.main, input.axis, mainLine))?.shift();
    if (twin === undefined) out.push({ main: mainLine });
    else {
      pairedBranchLines.add(twin);
      out.push({ main: mainLine, branch: twin });
    }
  }
  for (const branchLine of branchLines)
    if (!pairedBranchLines.has(branchLine)) out.push({ branch: branchLine });
  return out;
}

/** The draft's inserted lines in its own order, each with its twin of Main's when it has one. */
function inBranchOrder(origins: Origin[], branchLines: number[]): Origin[] {
  const byLine = new Map(
    origins.flatMap((origin) =>
      origin.branch === undefined ? [] : [[origin.branch, origin] as const],
    ),
  );
  return branchLines.map((line) => byLine.get(line) ?? { branch: line });
}

/** Whether a line of the starting point stays in the result. */
function keepsLine(
  input: AxisMergeInput,
  log: ConflictLog,
  basePosition: number,
  mainPosition: number,
  branchPosition: number,
  cuts: Cuts,
): boolean {
  if (!mainPosition && !branchPosition) return false;
  if (mainPosition && branchPosition) return true;
  const deletedBy: Side = mainPosition ? 'branch' : 'main';
  const label =
    input.axis === 'row'
      ? rowLabel(input.base, basePosition)
      : colLabel(input.base, basePosition, input.base.rowCount + 1);
  const cut = cuts.get(basePosition);
  if (cut) {
    const line = { ...input, basePosition, mainPosition, branchPosition, deletedBy, label };
    log.decide(lineCutsSpanConflict({ ...line, ...cut }), 'keep');
    return true;
  }
  const editedByOther =
    deletedBy === 'main'
      ? input.editedByBranch.has(basePosition)
      : input.editedByMain.has(basePosition);
  if (!editedByOther) return false;
  const conflict = lineDeleteEditConflict({
    ...input,
    basePosition,
    mainPosition,
    branchPosition,
    deletedBy,
    label,
  });
  return log.decide(conflict, 'delete') === 'keep';
}

/**
 * Where both sides replaced lines in one place: from `start`, the run of
 * lines either side deleted, when a line in it was deleted by both or one
 * side's new lines sit inside the other's deleted run, and both brought new
 * lines of their own. The two versions of the run cannot both be kept.
 */
function replacedRegion(
  input: AxisMergeInput,
  main: SideLayout,
  branch: SideLayout,
  start: number,
  baseLength: number,
): { end: number; mainLines: number[]; branchLines: number[] } | null {
  let end = start;
  while (end <= baseLength && (!main.positionOf[end] || !branch.positionOf[end])) end++;
  if (end === start) return null;
  const gaps = Array.from({ length: end - start + 1 }, (_, i) => start + i);
  // a record a side moved (a sort) is not deleted, and its copy is not a new line of the side's
  // own: a sort against inserts combines, it replaces nothing (the eighteenth review, should 8)
  const movedBy = {
    main: new Set(input.copies?.main?.values() ?? []),
    branch: new Set(input.copies?.branch?.values() ?? []),
  };
  const sideOf = (side: SideLayout): Side => (side === main ? 'main' : 'branch');
  const deletedBy = (side: SideLayout, line: number) =>
    line >= start && line < end && !side.positionOf[line] && !movedBy[sideOf(side)].has(line);
  // a side's new lines at a gap strictly inside the other's deleted run
  const inside = (side: SideLayout, other: SideLayout) =>
    gaps.some(
      (gap) => side.insertedBefore.has(gap) && deletedBy(other, gap - 1) && deletedBy(other, gap),
    );
  const touched =
    gaps.some((line) => deletedBy(main, line) && deletedBy(branch, line)) ||
    inside(main, branch) ||
    inside(branch, main);
  if (!touched) return null;
  const mainLines = gaps.flatMap((at) => main.insertedBefore.get(at) ?? []);
  const branchLines = gaps.flatMap((at) => branch.insertedBefore.get(at) ?? []);
  const inserted = insertedLines(input, mainLines, branchLines);
  const copy = (side: Side, line: number | undefined) =>
    line !== undefined && !!input.copies?.[side]?.has(line);
  const mainOwn = inserted.some(
    (origin) => origin.branch === undefined && !copy('main', origin.main),
  );
  const branchOwn = inserted.some(
    (origin) => origin.main === undefined && !copy('branch', origin.branch),
  );
  return mainOwn && branchOwn ? { end, mainLines, branchLines } : null;
}

/** Rows [from, to) one side replaced and the other edited. */
interface ReplaceEdit {
  from: number;
  to: number;
  replacedBy: Side;
}

/**
 * Where one side replaced rows the other edited: from each row, the run of
 * rows one side deleted and the other kept, when the deleting side put rows
 * of its own in their place (at a gap from just before the run to just after
 * it) and the other side edited one of them. A run that starts just after a
 * row both deleted, or that cuts an array formula or a data table, is left
 * to the rules for each row. Rows only (a column replaced and edited is
 * decided row by row as before).
 */
function replaceEdits(
  input: AxisMergeInput,
  main: SideLayout,
  branch: SideLayout,
  baseLength: number,
  cuts: Cuts,
): Map<number, ReplaceEdit> {
  const out = new Map<number, ReplaceEdit>();
  if (input.axis !== 'row') return out;
  const sides: Array<[Side, SideLayout, SideLayout, Set<number>]> = [
    ['main', main, branch, input.editedByBranch],
    ['branch', branch, main, input.editedByMain],
  ];
  for (const [replacedBy, deleter, keeper, editedByKeeper] of sides) {
    for (let from = 1; from <= baseLength; from++) {
      const deletedHere = (line: number) =>
        line <= baseLength && !deleter.positionOf[line] && !!keeper.positionOf[line];
      if (!deletedHere(from) || cuts.has(from)) continue;
      // a run just after a row both deleted is reached from inside that row's turn
      if (from > 1 && !main.positionOf[from - 1] && !branch.positionOf[from - 1]) continue;
      let to = from;
      while (deletedHere(to) && !cuts.has(to)) to++;
      const span = Array.from({ length: to - from + 1 }, (_, i) => from + i);
      const brought = span.some((gap) => deleter.insertedBefore.has(gap));
      const edited = span.some((line) => line < to && editedByKeeper.has(line));
      if (brought && edited && !out.has(from)) out.set(from, { from, to, replacedBy });
      from = to;
    }
  }
  return out;
}

/** The lines of the merged sheet along one axis, with where each came from. */
export function mergeAxis(input: AxisMergeInput, log: ConflictLog): AxisMergeResult {
  const baseLength = input.axis === 'row' ? input.base.rowCount : input.base.colCount;
  const main = sideLayout(input.mainPairs, baseLength, input.dropped?.main, input.kept?.main);
  const branch = sideLayout(
    input.branchPairs,
    baseLength,
    input.dropped?.branch,
    input.kept?.branch,
  );
  const folded = sameKeyAddedApart(input, main, branch, log);
  const cuts = cutLines(input, main, branch);
  const origins: Origin[] = [];
  const notices: string[] = [];
  let inserted = 0;
  let deleted = 0;
  const insertedAt = (at: number, winner: Side): Origin[] => {
    const mainLines = main.insertedBefore.get(at) ?? [];
    const branchLines = branch.insertedBefore.get(at) ?? [];
    const here = insertedLines(input, mainLines, branchLines);
    return winner === 'main'
      ? here.filter((origin) => origin.main !== undefined)
      : inBranchOrder(here, branchLines);
  };
  const replacedAndEdited = replaceEdits(input, main, branch, baseLength, cuts);
  const layoutOf = (side: Side) => (side === 'main' ? main : branch);
  const onlyOf = (side: Side, at: number): Origin[] =>
    (layoutOf(side).insertedBefore.get(at) ?? []).map((line) => ({ [side]: line }));
  for (let start = 1; start <= baseLength + 1; start++) {
    const region = replacedRegion(input, main, branch, start, baseLength);
    const replaceEdit = region ? undefined : replacedAndEdited.get(start);
    let gap = start;
    if (replaceEdit) {
      // one side replaced these rows, the other edited them: the decision's rows, in its order
      const { from, to, replacedBy } = replaceEdit;
      const editedBy: Side = replacedBy === 'main' ? 'branch' : 'main';
      const span = Array.from({ length: to - from + 1 }, (_, i) => from + i);
      const conflict = lineReplaceEditConflict({
        ...input,
        from,
        to,
        replacedBy,
        newLines: span.flatMap((at) => layoutOf(replacedBy).insertedBefore.get(at) ?? []),
        editedLines: span
          .slice(0, -1)
          .map((line) => layoutOf(editedBy).positionOf[line])
          .filter((line) => line > 0),
      });
      const choice = log.decide(conflict, replacedBy);
      if (choice === replacedBy) {
        // the replacing side's: as if nobody had edited the rows
        for (gap = from; gap < to; gap++) {
          const here = insertedLines(
            input,
            main.insertedBefore.get(gap) ?? [],
            branch.insertedBefore.get(gap) ?? [],
          );
          for (const item of here) origins.push(item);
          inserted += here.length;
          deleted++;
        }
        const here = insertedLines(
          input,
          main.insertedBefore.get(to) ?? [],
          branch.insertedBefore.get(to) ?? [],
        );
        for (const item of here) origins.push(item);
        inserted += here.length;
      } else {
        // the edited rows, with what the editing side inserted around them
        const editedRows: Origin[] = [];
        for (gap = from; gap < to; gap++) {
          for (const item of onlyOf(editedBy, gap)) editedRows.push(item);
          editedRows.push({ base: gap, [editedBy]: sourced(layoutOf(editedBy).positionOf[gap]) });
        }
        for (const item of onlyOf(editedBy, to)) editedRows.push(item);
        // and for both, the replacing side's rows: Main's version first
        const newRows = choice === 'both' ? span.flatMap((at) => onlyOf(replacedBy, at)) : [];
        const here =
          replacedBy === 'main' ? [...newRows, ...editedRows] : [...editedRows, ...newRows];
        for (const item of here) origins.push(item);
        inserted += here.filter((origin) => origin.base === undefined).length;
      }
      gap = to;
    } else if (region) {
      // both replaced the same lines, differently: one side's version of them, never both
      const conflict = lineReplaceConflict({ ...input, from: start, to: region.end, ...region });
      const winner: Side = log.decide(conflict, 'main') === 'branch' ? 'branch' : 'main';
      const kept = winner === 'main' ? main : branch;
      for (; gap < region.end; gap++) {
        const here = insertedAt(gap, winner);
        for (const item of here) origins.push(item);
        inserted += here.length;
        if (!kept.positionOf[gap]) {
          deleted++;
          continue;
        }
        origins.push({
          base: gap,
          main: sourced(main.positionOf[gap]),
          branch: sourced(branch.positionOf[gap]),
        });
      }
      const here = insertedAt(gap, winner);
      for (const item of here) origins.push(item);
      inserted += here.length;
    } else {
      // lines both sides deleted from here on, and the gaps around them
      while (gap <= baseLength && !main.positionOf[gap] && !branch.positionOf[gap]) gap++;
      deleted += gap - start;
      const gaps = Array.from({ length: gap - start + 1 }, (_, i) => start + i);
      const added = sameKeyAdded(
        input,
        gaps.flatMap((at) => main.insertedBefore.get(at) ?? []),
        gaps.flatMap((at) => branch.insertedBefore.get(at) ?? []),
        log,
      );
      const { mainLines, branchLines } = added;
      // past the starting point's last line: lines added below (or right of) the data
      const here =
        gap > baseLength
          ? appendedLines(input, mainLines, branchLines, origins.length + 1, notices)
          : insertedLines(input, mainLines, branchLines);
      for (const item of here) origins.push(item);
      inserted += here.length;
    }
    start = gap;
    if (gap > baseLength) break;
    const mainPosition = main.positionOf[gap];
    const branchPosition = branch.positionOf[gap];
    if (!keepsLine(input, log, gap, mainPosition, branchPosition, cuts)) {
      deleted++;
      continue;
    }
    origins.push({ base: gap, main: sourced(mainPosition), branch: sourced(branchPosition) });
  }
  const single = oneCopy(origins, input.copies, { main, branch });
  return {
    origins: single.origins,
    inserted: inserted - single.leftOut.length,
    deleted: deleted - single.restored.length,
    ...(notices.length ? { notices } : {}),
    ...(single.leftOut.length || folded.length
      ? { copiesLeftOut: [...single.leftOut, ...folded] }
      : {}),
    ...(single.restored.length ? { recordsRestored: single.restored } : {}),
  };
}
