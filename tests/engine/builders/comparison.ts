/**
 * The two guards on a comparison (review 9, item 12), for any pair of
 * models: its counts are what it lists, kind by kind, and its summary is
 * "No changes" only when it lists nothing; and a comparison that lists
 * nothing is of two models equal in everything the model holds. The
 * equality is written here apart from the diff, field by field, so it does
 * not share the diff's blind spots.
 */
import type { DocDiff } from '../../../src/engine/docx/diff';
import type { DocModel } from '../../../src/engine/docx/parse';
import type { CellChange } from '../../../src/engine/xlsx/classify';
import type { AxisEntry, StructuralChange, WorkbookDiff } from '../../../src/engine/xlsx/diff';
import { canonicalFormula } from '../../../src/engine/xlsx/formula';
import { isEmptyCell, type CellValue, type WorkbookModel } from '../../../src/engine/xlsx/types';

/** A value as the model holds it, numbers at the 15 digits Excel keeps. */
const valueKey = (value: CellValue): string =>
  typeof value === 'number' ? Number(value.toPrecision(15)).toString() : JSON.stringify(value);

/**
 * Where two workbook models differ, one field name each; empty when they are
 * equal. Left out, as about the file rather than what it holds (also-different.ts):
 * display text, `stale`, `recalcOnOpen`, `writtenCells`, `unmerged`, `faults`, `wayThrough`.
 */
export function workbookDifferences(a: WorkbookModel, b: WorkbookModel): string[] {
  const out = new Set<string>();
  const same = (field: string, x: unknown, y: unknown) => {
    if (JSON.stringify(x ?? null) !== JSON.stringify(y ?? null)) out.add(field);
  };
  same(
    'sheet names',
    a.sheets.map((s) => s.name),
    b.sheets.map((s) => s.name),
  );
  for (const [i, sheetA] of a.sheets.entries()) {
    const sheetB = b.sheets.find((s) => s.name === sheetA.name) ?? b.sheets[i];
    if (!sheetB) continue;
    const where = sheetA.name;
    same(
      `${where}: hidden`,
      sheetA.state ?? (sheetA.hidden ? 'hidden' : 'visible'),
      sheetB.state ?? (sheetB.hidden ? 'hidden' : 'visible'),
    );
    same(`${where}: column widths`, sheetA.colWidths ?? {}, sheetB.colWidths ?? {});
    same(
      `${where}: merges`,
      [...(sheetA.merges ?? [])].toSorted(),
      [...(sheetB.merges ?? [])].toSorted(),
    );
    same(`${where}: notes`, sheetA.notes ?? {}, sheetB.notes ?? {});
    same(
      `${where}: validations`,
      (sheetA.validations ?? []).map((v) => [v.ref, v.sig]),
      (sheetB.validations ?? []).map((v) => [v.ref, v.sig]),
    );
    same(
      `${where}: conditional formats`,
      (sheetA.conditionalFormats ?? []).map((v) => [v.ref, v.sig]),
      (sheetB.conditionalFormats ?? []).map((v) => [v.ref, v.sig]),
    );
    const keys = new Set([...Object.keys(sheetA.cells), ...Object.keys(sheetB.cells)]);
    for (const key of keys) {
      const x = sheetA.cells[key];
      const y = sheetB.cells[key];
      if (isEmptyCell(x) && isEmptyCell(y)) continue;
      const cell = (c: typeof x) =>
        c && !isEmptyCell(c)
          ? [
              c.formula === undefined ? null : canonicalFormula(c.formula),
              valueKey(c.value),
              c.numFmt ?? '',
              c.styleKey ?? '',
              Boolean(c.array),
              c.spill ?? '',
            ]
          : null;
      same(`${where}: cells`, cell(x), cell(y));
    }
  }
  same(
    'defined names',
    (a.names ?? []).map((n) => [n.name, n.scope ?? null, n.formula, n.hidden ?? null]),
    (b.names ?? []).map((n) => [n.name, n.scope ?? null, n.formula, n.hidden ?? null]),
  );
  same(
    'tables',
    (a.tables ?? []).map((t) => [
      t.name,
      t.sheet,
      t.r1,
      t.c1,
      t.r2,
      t.c2,
      t.columns,
      t.headerRows,
      t.totalsRows,
    ]),
    (b.tables ?? []).map((t) => [
      t.name,
      t.sheet,
      t.r1,
      t.c1,
      t.r2,
      t.c2,
      t.columns,
      t.headerRows,
      t.totalsRows,
    ]),
  );
  same('date system', Boolean(a.date1904), Boolean(b.date1904));
  same('precision as displayed', Boolean(a.precisionAsDisplayed), Boolean(b.precisionAsDisplayed));
  same('parts', a.parts ?? {}, b.parts ?? {});
  return [...out];
}

/** What the model holds of a block, its index aside. */
const block = (x: DocModel['blocks'][number]) => [
  x.kind,
  x.text,
  x.style ?? null,
  x.shape ?? null,
  x.look ?? null,
];

/** Where two document models differ; left out: block indexes, notices, faults. */
export function documentDifferences(a: DocModel, b: DocModel): string[] {
  const out = new Set<string>();
  const same = (field: string, x: unknown, y: unknown) => {
    if (JSON.stringify(x ?? null) !== JSON.stringify(y ?? null)) out.add(field);
  };
  same('blocks', a.blocks.map(block), b.blocks.map(block));
  same(
    'headers and footers',
    (a.headersFooters ?? []).map((h) => [h.key, h.text]),
    (b.headersFooters ?? []).map((h) => [h.key, h.text]),
  );
  same(
    'notes',
    (a.notes ?? []).map((n) => [n.kind, n.block, n.text]),
    (b.notes ?? []).map((n) => [n.kind, n.block, n.text]),
  );
  same('tracked changes', a.tracked ?? null, b.tracked ?? null);
  return [...out];
}

/** Where a workbook diff's counts or summary are not what it lists; empty when they are. */
/** Lines the grid shows inserted or deleted. */
const grid = (entries: AxisEntry[]) => entries.filter((e) => e.status !== 'same').length;
/** Lines the grid shows added at the end. */
const atEnd = (entries: AxisEntry[]) => entries.filter((e) => e.atEnd).length;
/** Words as the engine counts them (docx/diff.ts countWords). */
const words = (text: string) => text.split(/\s+/).filter(Boolean).length;

export function workbookCountFaults(diff: WorkbookDiff): string[] {
  const out: string[] = [];
  const total = new Map<string, number>();
  let changedSheets = 0;
  let sheetChanges = 0;
  for (const sheet of diff.sheets) {
    const name = sheet.newName ?? sheet.oldName;
    const cells = (test: (change: CellChange) => boolean) => sheet.changes.filter(test).length;
    const lines = (test: (line: StructuralChange) => boolean) =>
      sheet.structural.filter(test).length;
    const own = Number(['added', 'removed', 'renamed'].includes(sheet.status));
    // each count, from the lists alone (the tenth review: every number a page shows is a field)
    const listed: Record<string, number> = {
      input: cells((c) => c.type === 'input'),
      formula: cells((c) => c.type === 'formula'),
      recalc: cells((c) => c.type === 'recalc'),
      format: cells((c) => c.type === 'format'),
      hardcoded: cells((c) => Boolean(c.hardcoded)),
      formulaOnly: cells((c) => c.type === 'formula' && !c.hardcoded),
      rowsInserted: lines((l) => l.kind === 'row-inserted' && !l.atEnd),
      rowsAdded: lines((l) => l.kind === 'row-inserted' && Boolean(l.atEnd)),
      rowsDeleted: lines((l) => l.kind === 'row-deleted'),
      colsInserted: lines((l) => l.kind === 'col-inserted' && !l.atEnd),
      colsAdded: lines((l) => l.kind === 'col-inserted' && Boolean(l.atEnd)),
      colsDeleted: lines((l) => l.kind === 'col-deleted'),
      linesInserted: lines((l) => l.kind.endsWith('-inserted')),
      linesDeleted: lines((l) => l.kind.endsWith('-deleted')),
      edits: cells((c) => c.type !== 'recalc') + sheet.structural.length,
      changes: own + sheet.changes.length + sheet.structural.length,
    };
    for (const [kind, n] of Object.entries(listed)) {
      const counted = (sheet.counts as unknown as Record<string, number | undefined>)[kind];
      if (counted !== n) out.push(`${name}: ${kind} counted ${counted}, listed ${n}`);
      if (kind !== 'changes') total.set(kind, (total.get(kind) ?? 0) + n);
    }
    sheetChanges += listed.changes;
    // the "N recalculated cells" of a change list is the recalculated runs' cells: the same number
    const recalcRuns = sheet.runs
      .filter((run) => run.type === 'recalc')
      .reduce((n, run) => n + run.count, 0);
    if (recalcRuns !== listed.recalc)
      out.push(`${name}: ${recalcRuns} recalculated cells in runs, ${listed.recalc} listed`);
    if (sheet.changes.length + sheet.structural.length) changedSheets++;
    // a matched sheet whose rows or columns the grid shows inserted or deleted lists each
    if (sheet.status !== 'added' && sheet.status !== 'removed') {
      const rows = listed.rowsInserted + listed.rowsAdded + listed.rowsDeleted;
      const cols = listed.colsInserted + listed.colsAdded + listed.colsDeleted;
      if (grid(sheet.rows) !== rows)
        out.push(
          `${name}: ${grid(sheet.rows)} rows inserted or deleted in the grid, ${rows} listed`,
        );
      if (grid(sheet.cols) !== cols)
        out.push(
          `${name}: ${grid(sheet.cols)} columns inserted or deleted in the grid, ${cols} listed`,
        );
      if (atEnd(sheet.rows) !== listed.rowsAdded || atEnd(sheet.cols) !== listed.colsAdded)
        out.push(`${name}: lines added at the end in the grid differ from those listed`);
    }
  }
  for (const [kind, n] of total)
    if ((diff.counts as unknown as Record<string, number | undefined>)[kind] !== n)
      out.push(
        `workbook: ${kind} counted ${(diff.counts as unknown as Record<string, number>)[kind]}, listed ${n}`,
      );
  const statuses = (status: string) => diff.sheets.filter((s) => s.status === status).length;
  if (diff.counts.sheetsAdded !== statuses('added')) out.push('sheets added');
  if (diff.counts.sheetsRemoved !== statuses('removed')) out.push('sheets removed');
  if (diff.counts.sheetsRenamed !== statuses('renamed')) out.push('sheets renamed');
  if (diff.counts.sheetsChanged !== changedSheets) out.push('sheets changed');
  if ((diff.summary === 'No changes') !== workbookListsNothing(diff))
    out.push(`summary “${diff.summary}” against the lists`);
  const items = workbookItemsListed(diff);
  if (diff.counts.items !== items) out.push(`items ${diff.counts.items} against ${items} listed`);
  const also = diff.alsoDifferent?.length ?? 0;
  if (diff.counts.alsoDifferent !== also)
    out.push(`alsoDifferent ${diff.counts.alsoDifferent} against ${also} listed`);
  const entries = workbookEntriesListed(diff);
  if (diff.counts.changes !== entries)
    out.push(`changes ${diff.counts.changes} against ${entries} entries listed`);
  // the sheets' own numbers add up to the total; items and alsoDifferent belong to no sheet
  if (sheetChanges + items + also !== entries)
    out.push(
      `the sheets' changes ${sheetChanges}, items ${items} and ${also} more do not add up to ${entries}`,
    );
  return out;
}

/** The entries of a workbook diff's item lists (names, notes, tables...), counted here. */
function workbookItemsListed(diff: WorkbookDiff): number {
  let items = 0;
  for (const [key, value] of Object.entries(diff))
    if (
      !['sheets', 'notices', 'notRecalculated', 'alsoDifferent'].includes(key) &&
      Array.isArray(value)
    )
      items += value.length;
  return items;
}

/**
 * The entries a workbook diff lists, counted here apart from the engine: a sheet
 * added, removed or renamed, each cell change, each row or column, each item of
 * any item list, each phrase of alsoDifferent.
 */
function workbookEntriesListed(diff: WorkbookDiff): number {
  let entries = 0;
  for (const sheet of diff.sheets)
    entries +=
      Number(['added', 'removed', 'renamed'].includes(sheet.status)) +
      sheet.changes.length +
      sheet.structural.length;
  for (const [key, value] of Object.entries(diff))
    if (!['sheets', 'notices', 'notRecalculated'].includes(key) && Array.isArray(value))
      entries += value.length;
  return entries;
}

/** Whether a workbook diff lists nothing at all. */
export function workbookListsNothing(diff: WorkbookDiff): boolean {
  if (diff.sheets.some((s) => s.status !== 'unchanged' || s.changes.length || s.structural.length))
    return false;
  if (diff.alsoDifferent?.length) return false;
  for (const [key, value] of Object.entries(diff))
    if (
      !['sheets', 'notices', 'notRecalculated', 'alsoDifferent'].includes(key) &&
      Array.isArray(value) &&
      value.length
    )
      return false;
  return true;
}

/** The same for a document diff. */
export function documentCountFaults(diff: DocDiff): string[] {
  const out: string[] = [];
  const moved = diff.blocks.filter((b) => b.move?.from !== undefined).length;
  const listed = {
    modified: diff.blocks.filter((b) => b.status === 'modified').length,
    inserted: diff.blocks.filter((b) => b.status === 'inserted' && !b.move).length,
    deleted: diff.blocks.filter((b) => b.status === 'deleted' && !b.move).length,
    moved,
  };
  for (const [kind, n] of Object.entries(listed))
    if (diff.counts[kind as keyof typeof listed] !== n)
      out.push(`${kind} counted ${diff.counts[kind as keyof typeof listed]}, listed ${n}`);
  if ((diff.summary === 'No changes') !== documentListsNothing(diff))
    out.push(`summary “${diff.summary}” against the lists`);
  const entries =
    diff.blocks.filter((b) => b.status !== 'same' && b.move?.to === undefined).length +
    (diff.headersFooters?.length ?? 0) +
    (diff.notes?.length ?? 0) +
    (diff.alsoDifferent?.length ?? 0);
  if (diff.counts.changes !== entries)
    out.push(`changes ${diff.counts.changes} against ${entries} entries listed`);
  const items = (diff.headersFooters?.length ?? 0) + (diff.notes?.length ?? 0);
  if (diff.counts.items !== items) out.push(`items ${diff.counts.items} against ${items} listed`);
  const also = diff.alsoDifferent?.length ?? 0;
  if (diff.counts.alsoDifferent !== also)
    out.push(`alsoDifferent ${diff.counts.alsoDifferent} against ${also} listed`);
  // the words the summary gives are the words of the listed segments
  let added = 0;
  let removed = 0;
  // a move once, its words only when reworded too; the half it left counts nothing
  const counted = diff.blocks.filter(
    (one) =>
      one.status !== 'same' &&
      one.move?.to === undefined &&
      (one.move?.from === undefined || one.move.edited),
  );
  for (const shown of counted)
    for (const segment of shown.segments) {
      if (segment.op === 'ins') added += words(segment.text);
      if (segment.op === 'del') removed += words(segment.text);
    }
  if (diff.counts.wordsAdded !== added || diff.counts.wordsRemoved !== removed)
    out.push(
      `words +${diff.counts.wordsAdded}/−${diff.counts.wordsRemoved} against +${added}/−${removed} listed`,
    );
  return out;
}

export function documentListsNothing(diff: DocDiff): boolean {
  return (
    diff.blocks.every((b) => b.status === 'same') &&
    !diff.headersFooters?.length &&
    !diff.notes?.length &&
    !diff.alsoDifferent?.length
  );
}

/** Both guards on one pair of models of a kind: what each finds, one line each; empty when both hold. */
export function comparisonFaults(
  kind: 'xlsx' | 'docx',
  a: WorkbookModel | DocModel,
  b: WorkbookModel | DocModel,
  diff: (a: never, b: never) => WorkbookDiff | DocDiff,
): string[] {
  if (kind === 'xlsx') {
    const [x, y] = [a as WorkbookModel, b as WorkbookModel];
    const found = diff(x as never, y as never) as WorkbookDiff;
    const out = workbookCountFaults(found);
    if (workbookListsNothing(found))
      out.push(...workbookDifferences(x, y).map((field) => `empty, yet ${field} differ`));
    return out;
  }
  const [x, y] = [a as DocModel, b as DocModel];
  const found = diff(x as never, y as never) as DocDiff;
  const out = documentCountFaults(found);
  if (documentListsNothing(found))
    out.push(...documentDifferences(x, y).map((field) => `empty, yet ${field} differ`));
  return out;
}
