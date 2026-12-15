/**
 * What the self-check names as not carried (the merged file's `notCarried`):
 *
 * - every sentence, for every kind of place, side and what happened, reads
 *   right: the side's name in its case, one article, the direction true
 *   (the web track's eighth look, must B);
 * - a sheet's rows inserted and deleted on one side while the other hides a
 *   row, makes one taller, widens a column and types, with hidden rows,
 *   column widths and styled rows about already, names nothing
 *   when nothing was lost: places are read where the merge put them
 *   (eleventh review, should 1);
 * - a picture and a note the draft added, Main having typed elsewhere: if
 *   anything is named, it is the draft's change, never "neither changed".
 */
import ExcelJS from 'exceljs';
import * as fc from 'fast-check';
import { describe, expect, it } from 'vitest';
import { tableBook, withColumnInserted } from './builders/table-book';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import {
  notCarriedSentence,
  type NotCarriedSide,
  type NotCarriedWhat,
} from '../../src/engine/xlsx/selfcheck';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';

/** A place of each kind the comparison and the tally name, bare as they come. */
const PLACES = [
  'column widths on “Data”',
  'merged cells on “Data”',
  'the page setup on “Data”',
  'the view settings (frozen panes, zoom, gridlines) on “Data”',
  'something else on the sheet “Data” (x14:sparklineGroups)',
  'the formatting or authors of notes on “Data”',
  'the default format of cells (font, size, borders, alignment)',
  'the calculation settings (iteration, precision as displayed, manual calculation) of the workbook',
  'where the chart points outside the file',
  'macro project',
  'charts',
  'pictures on “Data”',
  'text box “TextBox 1” on “Data”',
  'links to an outside file (externalLink)',
  'parts of type “application/x-thing”',
  'the height, hiding or grouping of rows on “Data” (rows 3, 5)',
  'formats of cells beyond what the cell list shows (font, size, borders, alignment, protection, the format of an empty cell) on “Data” (C2)',
];
const SIDES: NotCarriedSide[] = ['main', 'draft'];
const WHATS: NotCarriedWhat[] = ['change', 'added-sheet', 'unchanged', 'neither'];

describe('every not-carried sentence reads right', () => {
  it.each(
    PLACES.flatMap((place) =>
      SIDES.flatMap((side) => WHATS.map((what) => [place, side, what] as const)),
    ),
  )('%s, %s, %s', (place, side, what) => {
    const sentence = notCarriedSentence(place, side, what);
    const own = side === 'draft' ? 'the draft’s' : 'Main’s';
    const other = side === 'draft' ? 'Main’s' : 'the draft’s';
    // one sentence, starting with a capital and ending with a full stop
    expect(sentence).toMatch(/^[A-Z][^]*\.$/);
    expect(sentence.slice(1)).not.toMatch(/\. [A-Z]/);
    // the side's name in the middle of a sentence is never capitalised
    expect(sentence.slice(1)).not.toMatch(/\bThe draft/);
    // one article: never "the the", "’s the", "file’s the"
    expect(sentence).not.toMatch(/\bthe the\b|’s the\b|\bthe (something|where|links?|parts?) /i);
    // the place is there, bare
    expect(sentence).toContain(place.replace(/^the /, ''));
    // and what it says, which way
    if (what === 'change') {
      expect(sentence.toLowerCase().startsWith(`${own.toLowerCase()} change to`)).toBe(true);
      expect(sentence).toMatch(new RegExp(`the merged file has ${other}\\.$`));
    }
    if (what === 'added-sheet')
      expect(sentence.toLowerCase()).toContain(
        `on a sheet ${side === 'draft' ? 'the draft' : 'main'} added`,
      );
    if (what === 'unchanged')
      expect(sentence).toMatch(new RegExp(`is not ${own}, though neither side changed it\\.$`));
    if (what === 'neither') expect(sentence).toMatch(/is neither Main’s nor the draft’s\.$/);
  });
});

/** A sheet of `rows` values, every third row hidden, columns B and C wide, row 4 filled grey. */
async function sheetBook(rows: number): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('Data');
  for (let r = 1; r <= rows; r++) {
    sheet.getCell(r, 1).value = `r${r}`;
    sheet.getCell(r, 2).value = r * 10;
    sheet.getCell(r, 3).value = { formula: `B${r}*2`, result: r * 20 };
    if (r % 3 === 0) sheet.getRow(r).hidden = true;
  }
  sheet.getColumn(2).width = 18;
  sheet.getColumn(3).width = 24;
  sheet.getRow(4).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDDDDD' } };
  sheet.getRow(4).height = 30;
  return Buffer.from(await wb.xlsx.writeBuffer());
}

type Move = { kind: 'insertRow' | 'deleteRow'; at: number };

/** The other side's own changes: a row hidden, a row made taller, a column widened, cells typed, a note added. */
async function otherSide(
  base: Buffer,
  rows: number,
  change: {
    hide: number;
    tall: number;
    wide: boolean;
    typed: Array<{ r: number; value: number }>;
    note?: number;
  },
): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(base as unknown as ExcelJS.Buffer);
  const sheet = wb.getWorksheet('Data');
  if (!sheet) throw new Error('the sheet is there');
  sheet.getRow(1 + (change.hide % rows)).hidden = true;
  sheet.getRow(1 + (change.tall % rows)).height = 42;
  if (change.wide) sheet.getColumn(4).width = 30;
  for (const cell of change.typed) sheet.getCell(1 + (cell.r % rows), 2).value = cell.value;
  if (change.note !== undefined) sheet.getCell(1 + (change.note % rows), 1).note = 'check this';
  return Buffer.from(await wb.xlsx.writeBuffer());
}

describe('rows moved on one side, cells typed on the other', () => {
  it('generated: nothing is named as not carried when nothing was lost', async () => {
    await fc.assert(
      fc.asyncProperty(
        fc.integer({ min: 6, max: 14 }),
        fc.array(
          fc.record({
            kind: fc.constantFrom('insertRow' as const, 'deleteRow' as const),
            at: fc.nat(),
          }),
          { minLength: 1, maxLength: 3 },
        ),
        fc.record({
          hide: fc.nat(),
          tall: fc.nat(),
          wide: fc.boolean(),
          typed: fc.array(fc.record({ r: fc.nat(), value: fc.integer({ min: 1, max: 999 }) }), {
            maxLength: 3,
          }),
          note: fc.option(fc.nat(), { nil: undefined }),
        }),
        fc.boolean(),
        async (rows, moves: Move[], change, movesOnMain) => {
          const base = await sheetBook(rows);
          // base's rows through the moves (0: a row inserted), to know which were deleted
          const lines = Array.from({ length: rows }, (_, i) => i + 1);
          const moving = moves.map((move) => {
            const row = 2 + (move.at % (lines.length - 1));
            if (move.kind === 'insertRow') lines.splice(row - 1, 0, 0);
            else lines.splice(row - 1, 1);
            return { kind: move.kind, sheet: 'Data', row };
          });
          // nothing lost: the other side changes no row the moves deleted, and the styled row stays
          const kept = new Set(lines);
          fc.pre(
            kept.has(4) &&
              kept.has(1 + (change.hide % rows)) &&
              kept.has(1 + (change.tall % rows)) &&
              (change.note === undefined || kept.has(1 + (change.note % rows))),
          );
          const moved = (await applyEditsDetailed(base, moving)).buffer;
          const typedFile = await otherSide(base, rows, change);
          const [main, draft] = movesOnMain ? [moved, typedFile] : [typedFile, moved];
          const [b, m, d] = await Promise.all([base, main, draft].map((x) => xlsxEngine.parse(x)));
          const merged = xlsxEngine.merge(b, m, d, {});
          if (merged.unresolved.length) return;
          const written = await merged.write({ base, main, branch: draft });
          const check = merged.selfCheck(await xlsxEngine.parse(written.buffer));
          expect(
            check.notCarried ?? [],
            JSON.stringify({ rows, moving, change, movesOnMain }),
          ).toEqual([]);
        },
      ),
      { numRuns: 40 },
    );
  });
});

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
  'base64',
);
async function rent(change: (wb: ExcelJS.Workbook, sheet: ExcelJS.Worksheet) => void) {
  const wb = new ExcelJS.Workbook();
  const sheet = wb.addWorksheet('Rent');
  sheet.getCell('A1').value = 'Base rent';
  sheet.getCell('B1').value = 1000;
  sheet.getCell('A2').value = 'Note';
  sheet.getCell('B2').value = 'x';
  change(wb, sheet);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

describe('a picture and a note the draft added, Main having typed', () => {
  it('names nothing as unchanged by both sides, and nothing of Main’s', async () => {
    const base = await rent(() => {});
    const main = await rent((_, sheet) => {
      sheet.getCell('A1').value = 'Rent (base)';
    });
    const draft = await rent((wb, sheet) => {
      sheet.addImage(
        wb.addImage({ buffer: PNG as unknown as ExcelJS.Buffer, extension: 'png' }),
        'D2:E4',
      );
      sheet.getCell('B2').value = 'changed by draft';
      sheet.getCell('B2').note = 'a note from the draft';
      sheet.getCell('B1').font = { bold: true, color: { argb: 'FFFF0000' } };
    });
    const [b, m, d] = await Promise.all([base, main, draft].map((x) => xlsxEngine.parse(x)));
    const merged = xlsxEngine.merge(b, m, d, {});
    const written = await merged.write({ base, main, branch: draft });
    const notCarried = merged.selfCheck(await xlsxEngine.parse(written.buffer)).notCarried ?? [];
    for (const sentence of notCarried) {
      expect(sentence).not.toMatch(/neither side changed/);
      expect(sentence).not.toMatch(/^Main’s change/);
    }
  });
});

type TableSide = { rename: boolean; insert?: 'B' | 'C' };

describe('columns changed inside one table by both sides', () => {
  // the twelfth review, should 7: a table holding both sides' column changes is not "neither"
  it('generated: nothing is named as not carried when nothing was lost', async () => {
    const tableSide = fc.record({
      rename: fc.boolean(),
      insert: fc.option(fc.constantFrom('B' as const, 'C' as const), { nil: undefined }),
    });
    await fc.assert(
      fc.asyncProperty(tableSide, tableSide, async (ours: TableSide, theirs: TableSide) => {
        const base = tableBook({ note: 'base' });
        const side = async (change: TableSide, name: string): Promise<Buffer> => {
          const renamed = change.rename ? tableBook({ note: 'base', amountName: 'Amount' }) : base;
          return change.insert ? withColumnInserted(renamed, change.insert, { name }) : renamed;
        };
        const [main, draft] = [await side(ours, 'M'), await side(theirs, 'D')];
        const [b, m, d] = await Promise.all([base, main, draft].map((x) => xlsxEngine.parse(x)));
        const merged = xlsxEngine.merge(b, m, d, {});
        if (merged.unresolved.length || merged.conflicts.length) return;
        const written = await merged.write({ base, main, branch: draft });
        if ((written.lost ?? []).length) return;
        const check = merged.selfCheck(await xlsxEngine.parse(written.buffer));
        expect(check.notCarried ?? [], JSON.stringify({ ours, theirs })).toEqual([]);
      }),
      { numRuns: 30 },
    );
  });
});
