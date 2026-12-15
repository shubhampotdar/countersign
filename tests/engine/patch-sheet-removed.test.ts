/**
 * A sheet one side removed is written by the patch writer: Main's file
 * without the sheet's part, its relationship and content type, and with the
 * defined names and selected tab of the sheets that stay moved to their new
 * places. A part that stays and still reads the removed sheet (a validation
 * list on another sheet) sends the write to the rebuild, which says so.
 */
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';
import { newProblems } from './builders/valid';

const SHEETS = ['Alpha', 'Beta', 'Gamma'];
const BETA_PART = 'xl/worksheets/sheet2.xml';

/**
 * The workbook of SHEETS less `without`: a name scoped to each sheet, Gamma's
 * tab selected; `listFromBeta` puts a validation list on Alpha that reads Beta.
 */
async function workbook(without?: string, listFromBeta = false): Promise<Buffer> {
  const plain = await makeXlsx({ Alpha: [['a', 1]], Beta: [['b', 2]], Gamma: [['c', 3]] });
  const zip = await JSZip.loadAsync(plain);
  const order = SHEETS.filter((name) => name !== without);
  let xml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const names = order
    .map(
      (name, i) => `<definedName name="Of${name}" localSheetId="${i}">${name}!$A$1</definedName>`,
    )
    .join('');
  xml = xml.replace(/<definedNames>[\s\S]*?<\/definedNames>/, '');
  xml = xml.replace('</sheets>', `</sheets><definedNames>${names}</definedNames>`);
  xml = xml.replace(/<bookViews>[\s\S]*?<\/bookViews>/, '');
  xml = xml.replace(
    '<sheets>',
    `<bookViews><workbookView activeTab="${order.indexOf('Gamma')}"/></bookViews><sheets>`,
  );
  if (without) {
    const rels = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? '';
    const id = new RegExp(`<sheet [^>]*name="${without}"[^>]*r:id="(\\w+)"`).exec(xml)?.[1];
    const path = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${id}"`).exec(
      rels,
    );
    const target = path?.[1] ?? path?.[2] ?? '';
    xml = xml.replace(new RegExp(`<sheet [^>]*name="${without}"[^>]*/>`), '');
    zip.file(
      'xl/_rels/workbook.xml.rels',
      rels.replace(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*/>`), ''),
    );
    const part = `xl/${target.replace(/^\/?xl\//, '')}`;
    zip.remove(part);
    const types = (await zip.file('[Content_Types].xml')?.async('string')) ?? '';
    zip.file(
      '[Content_Types].xml',
      types.replace(new RegExp(`<Override PartName="/${part}"[^>]*/>`), ''),
    );
  }
  zip.file('xl/workbook.xml', xml);
  if (listFromBeta) {
    const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? '';
    const list =
      '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="C1"><formula1>Beta!$A$1:$A$1</formula1></dataValidation></dataValidations>';
    zip.file(
      'xl/worksheets/sheet1.xml',
      sheet.includes('<pageMargins')
        ? sheet.replace('<pageMargins', `${list}<pageMargins`)
        : sheet.replace('</worksheet>', `${list}</worksheet>`),
    );
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

const editAlpha = async (file: Buffer) =>
  (await applyEditsDetailed(file, [{ kind: 'set', sheet: 'Alpha', addr: 'B1', input: '10' }]))
    .buffer;

describe.each([
  ['the draft removes a sheet, Main edits', 'branch'],
  ['Main removes a sheet, the draft edits', 'main'],
] as const)('%s', async (_, remover) => {
  const base = await workbook();
  const removed = await workbook('Beta');
  const edited = await editAlpha(base);
  const files =
    remover === 'branch'
      ? { base, main: edited, branch: removed }
      : { base, main: removed, branch: edited };

  it('is written by patching Main’s file, without the sheet and what only it reached', async () => {
    const [b, m, d] = await Promise.all(
      [files.base, files.main, files.branch].map((file) => parseXlsx(file)),
    );
    const merged = xlsxEngine.merge(b, m, d, {});
    expect(merged.unresolved).toEqual([]);
    const written = await merged.write(files);
    expect(written.writer).toBe('patch');
    const read = await parseXlsx(written.buffer);
    expect(read.sheets.map((sheet) => sheet.name)).toEqual(['Alpha', 'Gamma']);
    expect(read.sheets[0].cells['1:2']?.value).toBe(10);
    expect(read.names?.map((name) => [name.name, name.scope])).toEqual([
      ['OfAlpha', 'Alpha'],
      ['OfGamma', 'Gamma'],
    ]);
    expect(merged.selfCheck(read).residue).toEqual([]);
    const zip = await JSZip.loadAsync(written.buffer);
    const workbookXml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
    expect(workbookXml).toMatch(/activeTab="1"/);
    if (remover === 'branch') {
      expect(zip.file(BETA_PART)).toBeNull();
      const types = (await zip.file('[Content_Types].xml')?.async('string')) ?? '';
      expect(types).not.toContain(`/${BETA_PART}`);
      const rels = (await zip.file('xl/_rels/workbook.xml.rels')?.async('string')) ?? '';
      expect(rels).not.toContain('sheet2.xml');
    }
    const before = new Set(validatePackage(files.main).map((p) => p.message));
    expect(validatePackage(written.buffer).filter((p) => !before.has(p.message))).toEqual([]);
  });
});

describe('a sheet removed that another part still reads', () => {
  it('goes to the rebuild, which says why', async () => {
    const files = {
      base: await workbook(undefined, true),
      main: await editAlpha(await workbook(undefined, true)),
      branch: await workbook('Beta', true),
    };
    const [b, m, d] = await Promise.all(
      [files.base, files.main, files.branch].map((file) => parseXlsx(file)),
    );
    const merged = xlsxEngine.merge(b, m, d, {});
    expect(merged.unresolved.map((c) => c.kind)).toEqual([]);
    const written = await merged.write(files);
    expect(written.writer).toBe('rebuild');
    expect(written.reason).toMatch(/removed sheet “Beta”/);
  });
});

/** The workbook less `without`, with a name Total that read Beta (#REF! once it is gone, as Excel saves it). */
const named = async (without?: string) => {
  const zip = await JSZip.loadAsync(await workbook(without));
  const xml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  zip.file(
    'xl/workbook.xml',
    xml.replace(
      '</definedNames>',
      `<definedName name="Total">${without ? '#REF!' : 'Beta!'}$B$1</definedName></definedNames>`,
    ),
  );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
};
/** Alpha sums the table Prices on Beta; `without`, Beta is gone. */
const tabled = async (without: boolean) => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('Alpha').getCell('A1').value = {
    formula: 'SUM(Prices[Amount])',
  } as ExcelJS.CellFormulaValue;
  const beta = wb.addWorksheet('Beta');
  beta.addTable({
    name: 'Prices',
    ref: 'A1',
    columns: [{ name: 'Item' }, { name: 'Amount' }],
    rows: [
      ['Rent', 1000],
      ['Fees', 120],
    ],
  });
  wb.addWorksheet('Gamma').getCell('A1').value = 'c';
  if (without) wb.removeWorksheet(beta.id);
  return Buffer.from((await wb.xlsx.writeBuffer()) as ArrayBuffer);
};
describe('what reads a removed sheet from elsewhere', () => {
  it('a name that read it is written as the merge has it, #REF! as Excel saves it', async () => {
    const base = await named();
    const files = { base, main: await editAlpha(base), branch: await named('Beta') };
    const [b, m, d] = await Promise.all(
      [files.base, files.main, files.branch].map((file) => parseXlsx(file)),
    );
    const merged = xlsxEngine.merge(b, m, d, {});
    const written = await merged.write(files);
    expect(written.writer).toBe('patch');
    const read = await parseXlsx(written.buffer);
    expect(read.names?.find((name) => name.name === 'Total')?.formula).toBe('#REF!$B$1');
    // nothing wrong with the file the draft's own file did not have already
    expect(newProblems(written.buffer, [files.main, files.branch])).toEqual([]);
  });

  it('a formula that reads a table on it sends the write to the rebuild, which says why', async () => {
    const base = await tabled(false);
    const files = {
      base,
      main: (
        await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Gamma', addr: 'B1', input: '10' }])
      ).buffer,
      branch: await tabled(true),
    };
    const [b, m, d] = await Promise.all(
      [files.base, files.main, files.branch].map((file) => parseXlsx(file)),
    );
    const merged = xlsxEngine.merge(b, m, d, {});
    expect(merged.unresolved).toEqual([]);
    const written = await merged.write(files);
    expect(written.writer).toBe('rebuild');
    expect(written.reason).toMatch(/reads the table “Prices” on a removed sheet/);
  });
});
