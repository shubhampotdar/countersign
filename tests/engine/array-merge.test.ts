/**
 * A draft that edits an array formula is merged by the patch writer, the
 * array kept over its range (the fifth review's p10e: before, the merge went
 * to the rebuild, which wrote a plain formula cached as #VALUE!). A column
 * whose every cell changed is that column changed, not one deleted and
 * another inserted (p10b, p21: before, the merge was rebuilt "because
 * columns were inserted or deleted", which was false).
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { buildZip } from './builders/zip';
import { oneSheet } from './builders/packages';
import { must } from '../helpers';

const v = (at: string, n: number) => `<c r="${at}"><v>${n}</v></c>`;
const t = (at: string, text: string) => `<c r="${at}" t="inlineStr"><is><t>${text}</t></is></c>`;

/** Qty in A, notes in C, and D1:D3 = A2:A4*k entered as one array formula. */
const book = (k: number, note = 'n') =>
  buildZip(
    oneSheet(
      `<sheetData><row r="1">${t('A1', 'Qty')}${t('C1', 'Note')}<c r="D1"><f t="array" ref="D1:D3">A2:A4*${k}</f><v>${2 * k}</v></c></row>` +
        [2, 3, 4, 5, 6]
          .map(
            (r) =>
              `<row r="${r}">${v(`A${r}`, r)}${t(`C${r}`, r === 5 ? note : `n${r}`)}${r <= 3 ? v(`D${r}`, (r + 1) * k) : ''}</row>`,
          )
          .join('') +
        '</sheetData>',
    ),
  );

/** A1:A2 values and B1:B2 = A1:A2*k, the array the whole of column B. */
const narrow = (k: number, c1 = 0) =>
  buildZip(
    oneSheet(
      `<sheetData><row r="1">${v('A1', 1)}<c r="B1"><f t="array" ref="B1:B2">A1:A2*${k}</f><v>${k}</v></c>${v('C1', c1)}</row>` +
        `<row r="2">${v('A2', 2)}${v('B2', 2 * k)}</row><row r="3">${v('A3', 3)}</row></sheetData>`,
    ),
  );

async function merge(base: Buffer, main: Buffer, draft: Buffer) {
  const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
  const result = xlsxEngine.merge(b, m, d, {});
  const written = await result.write({ base, main, branch: draft });
  const sheet = await must(
    (await JSZip.loadAsync(written.buffer)).file('xl/worksheets/sheet1.xml'),
    'xl/worksheets/sheet1.xml',
  ).async('string');
  return { written, sheet, check: result.selfCheck(await xlsxEngine.parse(written.buffer)) };
}

describe('an array formula the draft edited', () => {
  it('is written by the patch writer as the same array over its range', async () => {
    const out = await merge(book(2), book(2, 'main-edit'), book(3));
    expect(out.written.writer).toBe('patch');
    expect(out.sheet).toContain('<c r="D1"><f t="array" ref="D1:D3">A2:A4*3</f><v>6</v></c>');
    expect(out.sheet).toContain('main-edit');
    expect(out.written.lost).toBeUndefined();
    expect(out.check.residue).toEqual([]);
  });

  it('filling a whole column is that column changed: the patch writer writes it', async () => {
    const out = await merge(narrow(2), narrow(2, 9), narrow(3));
    expect(out.written.writer).toBe('patch');
    expect(out.sheet).toContain('<f t="array" ref="B1:B2">A1:A2*3</f>');
    expect(out.sheet).toContain('<c r="C1"><v>9</v></c>');
    expect(out.check.residue).toEqual([]);
  });
});
