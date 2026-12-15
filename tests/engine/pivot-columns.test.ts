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
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { parseXlsx } from '../../src/engine/xlsx/parse';
import { pivotBook } from './builders/pivot-book';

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
    expect(cache).toContain('refreshOnLoad="1"');
    // the pivot table beside the records moves whole
    expect(pivot).toContain('<location ref="G1:H4"');
    expect(check.residue).toEqual([]);
    expect(check.ok).toBe(true);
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
    expect(cache).toContain('refreshOnLoad="1"');
    expect(pivot).toContain('<location ref="E1:F4"');
    expect(check.residue).toEqual([]);
    expect(check.ok).toBe(true);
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
