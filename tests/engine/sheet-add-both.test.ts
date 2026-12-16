/**
 * Both sides add a sheet of one name, with different contents, and each
 * reads its own from another sheet (the seventeenth review, c02 R2): one
 * sheet was kept and the other side's formula showed #REF!. Keeping both
 * is offered: the draft's sheet as "S2 (2)", its formulas pointing there.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { workbookParts, worksheet } from './builders/packages';
import { buildZip } from './builders/zip';

const text = (at: string, v: string) => `<c r="${at}" t="inlineStr"><is><t>${v}</t></is></c>`;
const S1 = (reader = '') =>
  worksheet(
    `<sheetData><row r="1">${text('A1', 'Name')}<c r="B1"><v>1</v></c>${reader}</row></sheetData>`,
  );
const added = (value: number) =>
  worksheet(
    `<sheetData><row r="1">${text('A1', 'New')}<c r="B1"><v>${value}</v></c></row></sheetData>`,
  );

describe('both sides add a sheet of one name', () => {
  const base = buildZip(workbookParts([S1()]));
  const main = buildZip(workbookParts([S1('<c r="C1"><f>S2!B1</f><v>55</v></c>'), added(55)]));
  const draft = buildZip(workbookParts([S1('<c r="D1"><f>S2!B1</f><v>99</v></c>'), added(99)]));

  it('offers keeping both, the draft’s renamed, each side’s formula reading its own sheet', async () => {
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const asked = xlsxEngine.merge(b, m, d, {});
    const conflict = asked.conflicts.find((one) => one.kind === 'sheet-add-add');
    expect(conflict?.options?.map((option) => option.key)).toEqual(['main', 'branch', 'both']);
    expect(conflict?.options?.[2].label).toBe('Keep both: Main’s as “S2”, the draft’s as “S2 (2)”');
    const result = xlsxEngine.merge(b, m, d, { [conflict?.id ?? '']: 'both' });
    expect(result.unresolved).toEqual([]);
    const written = await result.write({ base, main, branch: draft });
    const back = await xlsxEngine.parse(written.buffer);
    expect(back.sheets.map((sheet) => sheet.name)).toEqual(['S1', 'S2', 'S2 (2)']);
    const s1 = back.sheets[0];
    expect(s1.cells['1:3']?.formula).toBe('S2!B1');
    expect(s1.cells['1:4']?.formula).toBe("'S2 (2)'!B1");
    expect(back.sheets[1].cells['1:2']?.value).toBe(55);
    expect(back.sheets[2].cells['1:2']?.value).toBe(99);
    expect(result.selfCheck(back).residue).toEqual([]);
  });
});
