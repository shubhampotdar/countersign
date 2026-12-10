/**
 * Two draft changes the whole fast-forward sweep found silent (guard G):
 * a differential format removed or written twice in the middle of the list,
 * which gives every format after it another number, so the draft's rules
 * show other formats; and a sheet's link to a table removed or written
 * twice. Neither can be carried into Main's file as it stands, so each is
 * named, Main's kept. Styles appended at the end renumber nothing and are
 * not named.
 *
 * And one the law of the patch writer found (properties.test.ts, law 5): a
 * draft typing in the row after the last is read as a row added at the end,
 * which moves nothing; the writer moved the chart whose edge lies in that row.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';

const FILE = readFileSync(join(__dirname, '../fixtures/real/xlsx/simple-monthly-budget.xlsx'));

/** The file with `edit` made to the first part named by `part` that it changes. */
async function changed(part: RegExp, edit: (xml: string) => string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(FILE);
  for (const name of Object.keys(zip.files).filter((candidate) => part.test(candidate))) {
    const xml = (await zip.file(name)?.async('string')) ?? '';
    const next = edit(xml);
    if (next === xml) continue;
    zip.file(name, next);
    return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  }
  throw new Error(`no part ${part} the edit changes`);
}

/** Main types a value; the draft is `draft`: what the merge writes says it lost. */
async function lostWith(draft: Buffer): Promise<string[]> {
  const model = await parseXlsx(FILE);
  const sheet = model.sheets[0].name;
  const main = (await applyEditsDetailed(FILE, [{ kind: 'set', sheet, addr: 'Z1', input: '7' }]))
    .buffer;
  const result = xlsxEngine.merge(model, await parseXlsx(main), await parseXlsx(draft), {});
  const written = await result.write({ base: FILE, main, branch: draft });
  return written.lost ?? [];
}

const firstDxf = /<dxf>[\s\S]*?<\/dxf>/;

describe('a draft change that renumbers or relinks', () => {
  it('a differential format written twice in the middle: named', async () => {
    const draft = await changed(/^xl\/styles\.xml$/, (xml) =>
      xml.replace(firstDxf, (dxf) => dxf + dxf),
    );
    expect((await lostWith(draft)).join('\n')).toMatch(
      /formats of conditional formats.*numbers differ/,
    );
  });

  it('a differential format removed: named', async () => {
    const draft = await changed(/^xl\/styles\.xml$/, (xml) => xml.replace(firstDxf, ''));
    expect((await lostWith(draft)).join('\n')).toMatch(
      /formats of conditional formats.*numbers differ/,
    );
  });

  it('one appended at the end: nothing renumbered, nothing named', async () => {
    const draft = await changed(/^xl\/styles\.xml$/, (xml) =>
      xml.replace(/<\/dxfs>/, (end) => `${firstDxf.exec(xml)?.[0] ?? ''}${end}`),
    );
    expect(await lostWith(draft)).toEqual([]);
  });

  it('a sheet’s link to its table removed: named', async () => {
    const draft = await changed(/^xl\/worksheets\/sheet\d+\.xml$/, (xml) =>
      xml.replace(/<tableParts[\s\S]*?<\/tableParts>/, ''),
    );
    expect((await lostWith(draft)).join('\n')).toMatch(/which tables are on/);
  });
});

const drawing = async (bytes: Buffer): Promise<string | undefined> =>
  (await JSZip.loadAsync(bytes)).file('xl/drawings/drawing1.xml')?.async('string');

describe('a row the draft added after the last', () => {
  it('moves nothing in Main’s file: the chart over it stays where it was', async () => {
    const sheet = (await parseXlsx(FILE)).sheets[0];
    const typed = async (addr: string): Promise<Buffer> =>
      (await applyEditsDetailed(FILE, [{ kind: 'set', sheet: sheet.name, addr, input: '0' }]))
        .buffer;
    const [main, draft] = [await typed('A1'), await typed(`A${sheet.rowCount + 1}`)];
    const result = xlsxEngine.merge(
      await parseXlsx(FILE),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    const written = await result.write({ base: FILE, main, branch: draft });
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(await drawing(written.buffer)).toBe(await drawing(main));
    expect(result.selfCheck(await parseXlsx(written.buffer)).ok).toBe(true);
  });
});
