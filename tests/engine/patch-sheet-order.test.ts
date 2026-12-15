/**
 * Sheets moved by one side are written by the patch writer: Main's file with
 * its <sheet> elements in the merged order, and what refers to a sheet by its
 * place moved with it (a defined name's sheet, the selected tab), so nothing
 * else of Main's file is rebuilt. Both ways round, with an edit on the other
 * side.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { validatePackage } from '../../src/engine/common/validate';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { makeXlsx } from '../helpers';

const SHEETS = ['Alpha', 'Beta', 'Gamma'];

/** The workbook with a name scoped to Beta and Gamma's tab selected, its sheets in `order`. */
async function workbook(order: string[]): Promise<Buffer> {
  const plain = await makeXlsx({ Alpha: [['a', 1]], Beta: [['b', 2]], Gamma: [['c', 3]] });
  const zip = await JSZip.loadAsync(plain);
  const xml = (await zip.file('xl/workbook.xml')?.async('string')) ?? '';
  const tags = new Map(
    SHEETS.map((name) => [name, new RegExp(`<sheet [^>]*name="${name}"[^>]*/>`).exec(xml)?.[0]]),
  );
  const at = (name: string) => order.indexOf(name);
  const sheets = `<sheets>${order.map((name) => tags.get(name)).join('')}</sheets>`;
  const names = `<definedNames><definedName name="Rate" localSheetId="${at('Beta')}">Beta!$B$1</definedName></definedNames>`;
  let out = xml.replace(/<sheets>[\s\S]*?<\/sheets>/, sheets);
  out = out.includes('<definedNames')
    ? out.replace(/<definedNames>[\s\S]*?<\/definedNames>/, names)
    : out.replace('</sheets>', `</sheets>${names}`);
  // the selected tab: Gamma's
  out = out.replace(/<bookViews>[\s\S]*?<\/bookViews>/, '');
  out = out.replace(
    '<sheets>',
    `<bookViews><workbookView activeTab="${at('Gamma')}"/></bookViews><sheets>`,
  );
  zip.file('xl/workbook.xml', out);
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

describe.each([
  ['the draft moves the sheets, Main edits', 'branch'],
  ['Main moves the sheets, the draft edits', 'main'],
] as const)('%s', async (_, mover) => {
  const base = await workbook(SHEETS);
  const moved = await workbook(['Gamma', 'Alpha', 'Beta']);
  const edited = (
    await applyEditsDetailed(base, [{ kind: 'set', sheet: 'Alpha', addr: 'B1', input: '10' }])
  ).buffer;
  const files =
    mover === 'branch'
      ? { base, main: edited, branch: moved }
      : { base, main: moved, branch: edited };

  it('is written by patching Main’s file, in the moved order, with the edit and the name’s sheet', async () => {
    const [b, m, d] = await Promise.all(
      [files.base, files.main, files.branch].map((f) => parseXlsx(f)),
    );
    const merged = xlsxEngine.merge(b, m, d, {});
    expect(merged.unresolved).toEqual([]);
    const written = await merged.write(files);
    expect(written.writer).toBe('patch');
    const read = await parseXlsx(written.buffer);
    expect(read.sheets.map((sheet) => sheet.name)).toEqual(['Gamma', 'Alpha', 'Beta']);
    expect(read.sheets[1].cells['1:2']?.value).toBe(10);
    expect(read.names).toEqual([expect.objectContaining({ name: 'Rate', scope: 'Beta' })]);
    expect(merged.selfCheck(read).residue).toEqual([]);
    const xml =
      (await (await JSZip.loadAsync(written.buffer)).file('xl/workbook.xml')?.async('string')) ??
      '';
    expect(xml).toMatch(/activeTab="0"/);
    const before = new Set(validatePackage(files.main).map((p) => p.message));
    expect(validatePackage(written.buffer).filter((p) => !before.has(p.message))).toEqual([]);
  });
});
