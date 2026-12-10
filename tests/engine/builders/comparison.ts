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
import type { WorkbookDiff } from '../../../src/engine/xlsx/diff';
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
export function workbookCountFaults(diff: WorkbookDiff): string[] {
  const out: string[] = [];
  const total = {
    input: 0,
    formula: 0,
    recalc: 0,
    format: 0,
    hardcoded: 0,
    rowsInserted: 0,
    rowsDeleted: 0,
    colsInserted: 0,
    colsDeleted: 0,
  };
  let changedSheets = 0;
  for (const sheet of diff.sheets) {
    const listed = {
      input: sheet.changes.filter((c) => c.type === 'input').length,
      formula: sheet.changes.filter((c) => c.type === 'formula').length,
      recalc: sheet.changes.filter((c) => c.type === 'recalc').length,
      format: sheet.changes.filter((c) => c.type === 'format').length,
      hardcoded: sheet.changes.filter((c) => c.hardcoded).length,
      rowsInserted: sheet.structural.filter((s) => s.kind === 'row-inserted').length,
      rowsDeleted: sheet.structural.filter((s) => s.kind === 'row-deleted').length,
      colsInserted: sheet.structural.filter((s) => s.kind === 'col-inserted').length,
      colsDeleted: sheet.structural.filter((s) => s.kind === 'col-deleted').length,
    };
    for (const [kind, n] of Object.entries(listed)) {
      const counted = sheet.counts[kind as keyof typeof listed];
      if (counted !== n)
        out.push(`${sheet.newName ?? sheet.oldName}: ${kind} counted ${counted}, listed ${n}`);
      total[kind as keyof typeof total] += n;
    }
    if (sheet.changes.length + sheet.structural.length) changedSheets++;
    // a matched sheet whose rows or columns the grid shows inserted or deleted lists each
    if (sheet.status !== 'added' && sheet.status !== 'removed') {
      const rows = sheet.rows.filter((r) => r.status !== 'same').length;
      const cols = sheet.cols.filter((c) => c.status !== 'same').length;
      if (rows !== listed.rowsInserted + listed.rowsDeleted)
        out.push(
          `${sheet.newName}: ${rows} rows inserted or deleted in the grid, ${listed.rowsInserted + listed.rowsDeleted} listed`,
        );
      if (cols !== listed.colsInserted + listed.colsDeleted)
        out.push(
          `${sheet.newName}: ${cols} columns inserted or deleted in the grid, ${listed.colsInserted + listed.colsDeleted} listed`,
        );
    }
  }
  for (const [kind, n] of Object.entries(total))
    if (diff.counts[kind as keyof typeof total] !== n)
      out.push(`workbook: ${kind} counted ${diff.counts[kind as keyof typeof total]}, listed ${n}`);
  const statuses = (status: string) => diff.sheets.filter((s) => s.status === status).length;
  if (diff.counts.sheetsAdded !== statuses('added')) out.push('sheets added');
  if (diff.counts.sheetsRemoved !== statuses('removed')) out.push('sheets removed');
  if (diff.counts.sheetsRenamed !== statuses('renamed')) out.push('sheets renamed');
  if (diff.counts.sheetsChanged !== changedSheets) out.push('sheets changed');
  if ((diff.summary === 'No changes') !== workbookListsNothing(diff))
    out.push(`summary “${diff.summary}” against the lists`);
  const entries = workbookEntriesListed(diff);
  if (diff.counts.changes !== entries)
    out.push(`changes ${diff.counts.changes} against ${entries} entries listed`);
  return out;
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
