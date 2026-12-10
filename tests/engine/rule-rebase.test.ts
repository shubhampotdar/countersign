/**
 * A rule's formula is relative to the first cell of its range. When that
 * cell's row is deleted the rule starts at the next cell left, and its formula
 * is re-based there, as Excel does (fourth review, item 6): $A3>0 on A3:A5,
 * row 3 deleted, is $A3>0 on A3:A4, not #REF!>0. This holds in conditional
 * formats, their x14 form, and custom data validation, written by the patch
 * writer and as the diff and merge move rules. A reference to a deleted cell
 * is still #REF!, and the write says so.
 */
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { itemWorkbook } from './builders/items';
import JSZip from 'jszip';
import { must } from '../helpers';

const X14 = (f: string, sq: string): string =>
  `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="expression" priority="1" id="{00000000-0000-0000-0000-000000000001}"><xm:f>${f}</xm:f><x14:dxf/></x14:cfRule><xm:sqref>${sq}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`;
const CF = (f: string, sq: string): string =>
  `<conditionalFormatting sqref="${sq}"><cfRule type="expression" dxfId="0" priority="1"><formula>${f}</formula></cfRule></conditionalFormatting>`;

const ROWS = [[1], [2], [3], [4], [5], [6], [7], [8]];

async function afterDelete(tail: string, row: number) {
  const buf = itemWorkbook({ sheets: [{ name: 'S', rows: ROWS, tail }], dxfs: ['<dxf/>'] });
  const out = await applyEditsDetailed(buf, [{ kind: 'deleteRow', sheet: 'S', row }]);
  const zip = await JSZip.loadAsync(out.buffer);
  const xml = must(await zip.file('xl/worksheets/sheet1.xml')?.async('string'), 'sheet');
  return { out, buf, tail: xml.slice(xml.indexOf('</sheetData>')) };
}

describe('a rule whose first row is deleted', () => {
  it.each([
    [
      'a conditional format',
      CF('$A3&gt;0', 'A3:A5'),
      '<formula>$A3&gt;0</formula>',
      'sqref="A3:A4"',
    ],
    [
      'an x14 conditional format',
      X14('$A3&gt;0', 'A3:A5'),
      '<xm:f>$A3&gt;0</xm:f>',
      '<xm:sqref>A3:A4</xm:sqref>',
    ],
    [
      'custom data validation',
      '<dataValidations count="1"><dataValidation type="custom" allowBlank="1" sqref="A3:A5"><formula1>A3&gt;0</formula1></dataValidation></dataValidations>',
      '<formula1>A3&gt;0</formula1>',
      'sqref="A3:A4"',
    ],
    [
      'a rule over two ranges',
      CF('$A3&gt;0', 'A3:A5 A8'),
      '<formula>$A3&gt;0</formula>',
      'sqref="A3:A4 A7"',
    ],
    [
      'a rule whose first range goes whole',
      CF('$A3&gt;$B3', 'A3 C5:C6'),
      '<formula>$A4&gt;$B4</formula>',
      'sqref="C4:C5"',
    ],
  ])('is re-based on its new first cell: %s', async (_, tail, formula, range) => {
    const { out, tail: written } = await afterDelete(tail, 3);
    expect(out.writer).toBe('patch');
    expect(written).toContain(formula);
    expect(written).toContain(range);
    expect(out.notices.join(' ')).not.toContain('#REF!');
  });

  it('is moved the same way by the diff, which then sees no change', async () => {
    const { out, buf } = await afterDelete(CF('$A3&gt;0', 'A3:A5'), 3);
    const diff = xlsxEngine.diff(await xlsxEngine.parse(buf), await xlsxEngine.parse(out.buffer));
    expect(diff.conditionalFormats ?? []).toEqual([]);
  });

  it('keeps #REF! for a cell it names that was deleted, and the write says so', async () => {
    const { out, tail } = await afterDelete(CF('$A3&lt;&gt;$A2', 'A3:A5'), 2);
    expect(tail).toContain('<formula>$A2&lt;&gt;#REF!</formula>');
    expect(out.notices).toContain(
      '1 rule on S refers to cells that were deleted, and shows #REF!.',
    );
  });
});
