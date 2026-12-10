/**
 * Items the two sides changed in ways that meet (fourth review, items 8 and
 * 10): a rule one side recoloured and the other extended is one rule changed
 * twice, a conflict whose decision leaves one rule, not both; and a note one
 * side added or edited on a row the other deleted is a row delete/edit
 * conflict, as an edited cell there is, rather than the note going silently.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { itemWorkbook, type ItemBook, type ItemSheet } from './builders/items';
import JSZip from 'jszip';
import { must } from '../helpers';

const ROWS = [
  [1, 1],
  [2, 2],
  [3, 3],
  [4, 4],
  [5, 5],
  [6, 6],
];
const RED = '<dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>';
const GREEN = '<dxf><fill><patternFill><bgColor rgb="FF00FF00"/></patternFill></fill></dxf>';
const rule = (sqref: string): string =>
  `<conditionalFormatting sqref="${sqref}"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>3</formula></cfRule></conditionalFormatting>`;
const sheet = (extra: Partial<ItemSheet> = {}): ItemSheet => ({ name: 'S', rows: ROWS, ...extra });

async function merge3(base: ItemBook, main: ItemBook, draft: ItemBook, decide?: 'main' | 'branch') {
  const files = { base: itemWorkbook(base), main: itemWorkbook(main), branch: itemWorkbook(draft) };
  const models = await Promise.all(
    [files.base, files.main, files.branch].map((bytes) => parseXlsx(bytes)),
  );
  const first = xlsxEngine.merge(models[0], models[1], models[2], {});
  const decisions = decide
    ? Object.fromEntries(first.conflicts.map((conflict) => [conflict.id, decide]))
    : {};
  const merged = xlsxEngine.merge(models[0], models[1], models[2], decisions);
  const out = await merged.write(files);
  const zip = await JSZip.loadAsync(out.buffer);
  const xml = must(await zip.file('xl/worksheets/sheet1.xml')?.async('string'), 'sheet');
  const written = await parseXlsx(out.buffer);
  return { first, merged, tail: xml.slice(xml.indexOf('</sheetData>')), written };
}

describe('a conditional format Main recoloured and the draft extended', () => {
  const base = { sheets: [sheet({ tail: rule('A1:A6') })], dxfs: [RED] };
  const main = { sheets: [sheet({ tail: rule('A1:A6') })], dxfs: [GREEN] };
  const draft = { sheets: [sheet({ tail: rule('A1:A10') })], dxfs: [RED] };

  it('is one conflict; decided for Main, Main’s rule alone is written', async () => {
    const { first, tail, merged, written } = await merge3(base, main, draft, 'main');
    expect(first.conflicts.map((conflict) => conflict.id)).toEqual(['item|format:s:A1:A6#0']);
    expect(tail.match(/<conditionalFormatting /g)).toHaveLength(1);
    expect(tail).toContain('sqref="A1:A6"');
    expect(merged.selfCheck(written).residue).toEqual([]);
  });

  it('decided for the draft, the draft’s rule alone is written', async () => {
    const { tail, merged, written } = await merge3(base, main, draft, 'branch');
    expect(tail.match(/<conditionalFormatting /g)).toHaveLength(1);
    expect(tail).toContain('sqref="A1:A10"');
    expect(merged.selfCheck(written).residue).toEqual([]);
  });
});

describe('a note on a row Main deleted', () => {
  const without3 = ROWS.filter((_, i) => i !== 2);
  it.each([
    ['added by the draft', undefined, { A3: 'check' }],
    ['edited by the draft', { A3: 'old' }, { A3: 'new' }],
  ])('%s is a row delete/edit conflict', async (_, before, after) => {
    const { first } = await merge3(
      { sheets: [sheet({ notes: before })] },
      { sheets: [sheet({ rows: without3 })] },
      { sheets: [sheet({ notes: after })] },
    );
    expect(first.conflicts.map((conflict) => [conflict.id, conflict.kind])).toEqual([
      ['row|S|3', 'row-delete-edit'],
    ]);
  });
});
