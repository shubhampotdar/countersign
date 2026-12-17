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
import { describe, expect, it } from 'vitest';
import { tableBook, withColumnInserted } from './builders/table-book';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import type { WorkbookModel } from '../../src/engine/xlsx/types';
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

/** The other side's own changes, by base row: a row hidden, a row made taller, a column widened, cells typed, a note added. */
interface OtherChange {
  hide: number;
  tall: number;
  wide: boolean;
  typed: Array<{ r: number; value: number }>;
  note?: number;
}

async function otherSide(base: Buffer, change: OtherChange): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(base as unknown as ExcelJS.Buffer);
  const sheet = wb.getWorksheet('Data');
  if (!sheet) throw new Error('the sheet is there');
  sheet.getRow(change.hide).hidden = true;
  sheet.getRow(change.tall).height = 42;
  if (change.wide) sheet.getColumn(4).width = 30;
  for (const cell of change.typed) sheet.getCell(cell.r, 2).value = cell.value;
  if (change.note !== undefined) sheet.getCell(change.note, 1).note = 'check this';
  return Buffer.from(await wb.xlsx.writeBuffer());
}

/** Every sequence of one to three row inserts and deletes (14), the shorter first. */
const SEQUENCES: Move['kind'][][] = [1, 2, 3].flatMap((length) =>
  Array.from({ length: 2 ** length }, (_, bits) =>
    Array.from({ length }, (__, k) =>
      (bits >> (length - 1 - k)) % 2 === 0 ? ('insertRow' as const) : ('deleteRow' as const),
    ),
  ),
);

/** A side's file after some moves: its base rows in order (0: a row inserted), and the moves. */
interface Moved {
  buffer: Buffer;
  lines: number[];
  moving: Array<{ kind: Move['kind']; sheet: string; row: number }>;
}

describe('rows moved on one side, cells typed on the other', () => {
  // every sequence of one to three inserts and deletes on a sheet of 6 rows and on one of 13, the
  // moves on Main for one and on the draft for the other: 28 cases, every sequence both ways (it
  // drew 40 at random, no sequence or direction sure to come). Each move is one engine edit, which
  // writes and recalculates the file: a sequence's file is its prefix's moved once more, as the
  // edits are applied one after another anyway, so each of the 28 sequences costs one edit
  it('generated: nothing is named as not carried when nothing was lost', async () => {
    for (const [size, rows] of [6, 13].entries()) {
      const base = await sheetBook(rows);
      const b = await xlsxEngine.parse(base);
      const made = new Map<string, Moved>([
        ['', { buffer: base, lines: Array.from({ length: rows }, (_, i) => i + 1), moving: [] }],
      ]);
      for (const [i, kinds] of SEQUENCES.entries()) {
        const prefix = made.get(kinds.slice(0, -1).join());
        if (!prefix) throw new Error('the shorter sequence is made first');
        const kind = kinds[kinds.length - 1];
        // a row from 2 to the last, as the moves were drawn; the styled row 4 is never deleted
        const lines = [...prefix.lines];
        let row = 2 + ((size * 5 + i * 3) % (lines.length - 1));
        if (kind === 'deleteRow' && lines[row - 1] === 4)
          row = row < lines.length ? row + 1 : row - 1;
        if (kind === 'insertRow') lines.splice(row - 1, 0, 0);
        else lines.splice(row - 1, 1);
        const step = { kind, sheet: 'Data', row };
        const buffer = (await applyEditsDetailed(prefix.buffer, [step])).buffer;
        const moved: Moved = { buffer, lines, moving: [...prefix.moving, step] };
        made.set(kinds.join(), moved);
        // nothing lost: the other side changes no row the moves deleted, and the styled row stays
        // (drawn cases breaking this were thrown away; those typing in a deleted row went unchecked)
        const kept = lines.filter((line) => line > 0).toSorted((x, y) => x - y);
        const change: OtherChange = {
          hide: kept[i % kept.length],
          tall: kept[(i * 3 + 1) % kept.length],
          wide: i % 2 === 1,
          // in kept rows: one typed in a deleted row is a conflict, which ends the case unchecked
          typed: Array.from({ length: i % 4 }, (_, k) => ({
            r: kept[(i * 7 + k * 5) % kept.length],
            value: 1 + ((i * 97 + k * 31) % 999),
          })),
          ...(i % 3 === 2 ? {} : { note: kept[(i * 5 + 2) % kept.length] }),
        };
        expect(kept).toContain(4);
        const movesOnMain = (size + i) % 2 === 0;
        const typedFile = await otherSide(base, change);
        const [main, draft] = movesOnMain ? [buffer, typedFile] : [typedFile, buffer];
        const [m, d] = await Promise.all([main, draft].map((x) => xlsxEngine.parse(x)));
        const merged = xlsxEngine.merge(b, m, d, {});
        expect(merged.unresolved, JSON.stringify({ rows, moving: moved.moving, change })).toEqual(
          [],
        );
        const written = await merged.write({ base, main, branch: draft });
        const check = merged.selfCheck(await xlsxEngine.parse(written.buffer));
        expect(
          check.notCarried ?? [],
          JSON.stringify({ rows, moving: moved.moving, change, movesOnMain }),
        ).toEqual([]);
      }
    }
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
  // every side against every side: 36 cases, each once (it drew 30 at random from these, repeating
  // some and missing others), each side's file made and read once, not once a case
  it('generated: nothing is named as not carried when nothing was lost', async () => {
    const base = tableBook({ note: 'base' });
    const b = await xlsxEngine.parse(base);
    const renamed = tableBook({ note: 'base', amountName: 'Amount' });
    const sides: TableSide[] = [false, true].flatMap((rename) =>
      [undefined, 'B' as const, 'C' as const].map((insert) => ({ rename, insert })),
    );
    /** Each side's file and model, its inserted column named `name`. */
    const made = async (name: string) =>
      Promise.all(
        sides.map(async (change): Promise<[Buffer, WorkbookModel]> => {
          const from = change.rename ? renamed : base;
          const file = change.insert
            ? await withColumnInserted(from, change.insert, { name })
            : from;
          return [file, await xlsxEngine.parse(file)];
        }),
      );
    const [mains, drafts] = [await made('M'), await made('D')];
    for (const [i, ours] of sides.entries())
      for (const [j, theirs] of sides.entries()) {
        const [[main, m], [draft, d]] = [mains[i], drafts[j]];
        const merged = xlsxEngine.merge(b, m, d, {});
        if (merged.unresolved.length || merged.conflicts.length) continue;
        const written = await merged.write({ base, main, branch: draft });
        if ((written.lost ?? []).length) continue;
        const check = merged.selfCheck(await xlsxEngine.parse(written.buffer));
        expect(check.notCarried ?? [], JSON.stringify({ ours, theirs })).toEqual([]);
      }
  });
});
