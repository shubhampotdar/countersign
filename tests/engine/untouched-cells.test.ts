/**
 * Untouched means identical (guard E of the fifth review). After a row insert
 * or delete written by the patch writer, every worksheet part of every real
 * workbook is exactly the expected part: the original moved by a separate,
 * simple shift (builders/simple-shift.ts), which shares no code with the
 * engine. Nothing is stripped before comparing: the whole part, the cells
 * and what is outside them (merges, rules, links, the dimension, the view,
 * extensions), on the edited sheet and every other.
 *
 * Each sheet is edited at its first row, its middle row and its last row,
 * inserting and deleting. Two things are taken as written rather than
 * expected: the value of a cell the oracle names as one a recalculation
 * changes (a position function, or a range the edit resized), which a text
 * shift cannot compute; and the edits the engine refuses (counted below,
 * with the reason each gives).
 */
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DEFAULT_LIMITS } from '../../src/engine/common/limits';
import { openPackage, partText } from '../../src/engine/xlsx/package';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { must } from '../helpers';
import { writtenOrRefused } from './builders/valid';
import { recalculated, shiftedSheet, withValuesOf } from './builders/simple-shift';

const DIR = join(__dirname, '../fixtures/real/xlsx');
const FILES = readdirSync(DIR).filter((name) => name.endsWith('.xlsx'));

/**
 * The edits skipped, per file, because the engine refuses them (it rebuilds
 * the file instead, which is held to naming what it loses, elsewhere): what
 * Excel itself refuses, a row edit inside a pivot table or one deleting a
 * table's header row.
 */
const SKIPPED: Record<string, { count: number; reason: RegExp }> = {
  'ExcelPivotTableSample.xlsx': {
    count: 8,
    reason: /inside a pivot table|deletes the header row of the table/,
  },
  'StructuredReferences.xlsx': { count: 1, reason: /deletes the header row of the table/ },
};

/** Cells whose value the edits change by recalculation, taken as written, per file (all edits). */
const RECALCULATED: Record<string, number> = {
  'FormulaEvalTestData_Copy.xlsx': 348,
  'xlookup.xlsx': 10,
};

/** Each sheet's worksheet part, by sheet name. */
async function sheetParts(buffer: Buffer): Promise<Map<string, string>> {
  const pkg = must(await openPackage(buffer, DEFAULT_LIMITS), 'a package');
  const out = new Map<string, string>();
  for (const [name, path] of pkg.sheetPaths) out.set(name, await partText(pkg.zip, path));
  return out;
}

describe.each(FILES)('%s', (name) => {
  const buf = readFileSync(join(DIR, name));

  it('writes every worksheet part as the simple shift of the original, at the first, middle and last rows', async () => {
    const model = await parseXlsx(buf);
    const before = await sheetParts(buf);
    let skipped = 0;
    let taken = 0;
    for (const sheet of model.sheets) {
      const last = Math.max(1, sheet.rowCount);
      for (const row of new Set([1, Math.ceil(last / 2), last]))
        for (const kind of ['insertRow', 'deleteRow'] as const) {
          const edit = { kind, sheet: sheet.name, row };
          // deleting a table's header row is refused (the rebuild would drop the table its formulas use)
          const out = await writtenOrRefused(
            applyEditsDetailed(buf, [edit]),
            /deletes the header row of the table/,
          );
          if (!out) {
            expect(SKIPPED[name]?.reason.source ?? '').toContain(
              'deletes the header row of the table',
            );
            skipped++;
            continue;
          }
          if (out.writer !== 'patch') {
            expect(out.reason, `${sheet.name} ${kind} ${row}`).toMatch(
              SKIPPED[name]?.reason ?? /^$/,
            );
            skipped++;
            continue;
          }
          const after = await sheetParts(out.buffer);
          for (const [sheetName, xml] of before) {
            const written = must(after.get(sheetName), sheetName);
            const names = recalculated(xml, sheetName, edit);
            taken += names.size;
            const expected = withValuesOf(
              shiftedSheet(xml, sheetName, edit),
              written,
              names,
              sheetName,
            );
            expect(written, `${sheet.name} ${kind} ${row}, the part of ${sheetName}`).toBe(
              expected,
            );
          }
        }
    }
    expect(skipped).toBe(SKIPPED[name]?.count ?? 0);
    expect(taken).toBe(RECALCULATED[name] ?? 0);
  }, 120_000);
});
