/**
 * A column inserted or deleted inside the records a pivot table reads, on
 * the patch writer. Excel moves the pivot cache's source range with the
 * columns and keeps the cache's fields as last refreshed: the new column is
 * a field once the pivot table is refreshed, and a deleted one leaves it
 * then. The merge does the same and marks the cache to refresh when Excel
 * opens the file. A column edit through a pivot table's own output is one
 * Excel refuses (it can only come from a side that had no pivot table
 * there): the rebuild writes it, naming the pivot table it loses and why, so
 * nothing is written without accepting that.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { applyEditsDetailed } from '../../src/engine/xlsx/write';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { pivotBook } from './builders/pivot-book';

/**
 * Whether the pivot cache is marked to refresh when Excel opens the file, as
 * an XML reader reads it: the root's attribute, and the root holding no text
 * (an attribute written after the start tag's `>` reads as text).
 */
function refreshesOnLoad(cache: string): boolean {
  const root = new DOMParser().parseFromString(cache, 'text/xml').documentElement;
  if (!root) throw new Error('the cache reads as XML');
  const text = Array.from(root.childNodes).filter((node) => node.nodeType === 3);
  expect(text.map((node) => node.nodeValue)).toEqual([]);
  return root.getAttribute('refreshOnLoad') === '1';
}

async function merged(base: Buffer, main: Buffer, draft: Buffer) {
  const result = xlsxEngine.merge(
    await parseXlsx(base),
    await parseXlsx(main),
    await parseXlsx(draft),
    {},
  );
  const written = await result.write({ base, main, branch: draft });
  const zip = await JSZip.loadAsync(written.buffer);
  const read = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
  return {
    result,
    written,
    cache: await read('xl/pivotCache/pivotCacheDefinition1.xml'),
    pivot: await read('xl/pivotTables/pivotTable1.xml'),
    check: result.selfCheck(await parseXlsx(written.buffer)),
  };
}

describe('a column edit inside the records a pivot table reads', () => {
  it('a column inserted: patched, the source widened and the cache refreshed on opening', async () => {
    const base = pivotBook();
    const { written, cache, pivot, check } = await merged(
      base,
      pivotBook({ note: 'main' }),
      pivotBook({ inserted: true }),
    );
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(cache).toContain('<worksheetSource ref="A1:D4" sheet="S1"/>');
    expect(refreshesOnLoad(cache)).toBe(true);
    // the pivot table beside the records moves whole
    expect(pivot).toContain('<location ref="G1:H4"');
    expect(check.residue).toEqual([]);
    expect(check.ok).toBe(true);
    // the draft's change carried: the writer's own mark to refresh is not a difference (fourteenth review, minor 1)
    expect(check.notCarried ?? []).toEqual([]);
  });

  it('a column deleted: patched, the source narrowed and the cache refreshed on opening', async () => {
    const base = pivotBook();
    const { written, cache, pivot, check } = await merged(
      base,
      pivotBook({ note: 'main' }),
      pivotBook({ deleted: true }),
    );
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(cache).toContain('<worksheetSource ref="A1:B4" sheet="S1"/>');
    expect(refreshesOnLoad(cache)).toBe(true);
    expect(pivot).toContain('<location ref="E1:F4"');
    expect(check.residue).toEqual([]);
    expect(check.ok).toBe(true);
    // the draft's change carried: the writer's own mark to refresh is not a difference (fourteenth review, minor 1)
    expect(check.notCarried ?? []).toEqual([]);
  });

  it('by Main, with the draft changing a cell: Main’s cache as it is, refreshed on opening', async () => {
    const base = pivotBook();
    const { written, cache, check } = await merged(
      base,
      pivotBook({ inserted: true }),
      pivotBook({ note: 'draft' }),
    );
    expect(written.writer).toBe('patch');
    expect(written.lost ?? []).toEqual([]);
    expect(cache).toContain('<worksheetSource ref="A1:D4" sheet="S1"/>');
    expect(check.ok).toBe(true);
    expect(check.notCarried ?? []).toEqual([]);
  });
});

describe('a column edit through a pivot table’s output', () => {
  it('is not patched, as Excel refuses it: the pivot table it loses named, and why', async () => {
    const base = pivotBook();
    const { written } = await merged(
      base,
      pivotBook({ note: 'main' }),
      pivotBook({ throughPivot: true }),
    );
    expect(written.writer).toBe('rebuild');
    expect(written.lost).toEqual(expect.arrayContaining(['1 pivot table', '1 pivot cache']));
    expect(written.notices.join('\n')).toContain(
      'The file was rebuilt because a column edit falls inside a pivot table on “S1”.',
    );
  });
});

describe('a pivot cache the draft refreshed, carried by the parts merge', () => {
  it('is marked to refresh in its start tag, not after it (thirteenth review, A)', async () => {
    const base = readFileSync(join(__dirname, '../fixtures/real/xlsx/ExcelPivotTableSample.xlsx'));
    const main = (
      await applyEditsDetailed(base, [
        { kind: 'set', sheet: 'Tabelle1', addr: 'J1', input: 'main note' },
      ])
    ).buffer;
    // the draft's row inserted, its cache without the mark: the merge adds it
    const inserted = await JSZip.loadAsync(
      (await applyEditsDetailed(base, [{ kind: 'insertRow', sheet: 'Tabelle1', row: 3 }])).buffer,
    );
    const name = 'xl/pivotCache/pivotCacheDefinition1.xml';
    const own = (await inserted.file(name)?.async('string')) ?? '';
    expect(own).toContain(' refreshOnLoad="1"');
    inserted.file(name, own.replace(' refreshOnLoad="1"', ''));
    const draft = await inserted.generateAsync({ type: 'nodebuffer' });
    const result = xlsxEngine.merge(
      await parseXlsx(base),
      await parseXlsx(main),
      await parseXlsx(draft),
      {},
    );
    const written = await result.write({ base, main, branch: draft });
    const zip = await JSZip.loadAsync(written.buffer);
    for (const part of Object.keys(zip.files).filter((n) =>
      /pivotCacheDefinition\d+\.xml$/.test(n),
    )) {
      const cache = (await zip.file(part)?.async('string')) ?? '';
      if (cache.includes('refreshOnLoad')) expect(refreshesOnLoad(cache)).toBe(true);
    }
    expect(refreshesOnLoad((await zip.file(name)?.async('string')) ?? '')).toBe(true);
  });
});
