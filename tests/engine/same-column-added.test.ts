/**
 * Both sides adding the same empty column at the same place of a table: the
 * column pairing makes them one, and one column is no clash, so it keeps its
 * name (the thirteenth review, E). Until then the draft's was still named as
 * Excel names a second one (Note2), and the merge was refused.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { tableBook, withColumnInserted } from './builders/table-book';

describe('the same column added to a table by both sides, at the same place', () => {
  it.each<[string, 'A' | 'B' | 'C', { id?: number }, { id?: number }]>([
    ['inserted at B, the same id', 'B', {}, {}],
    ['inserted at B, different ids', 'B', { id: 7 }, { id: 8 }],
    ['appended at the right edge', 'C', {}, {}],
  ])('%s: one column Note, merged with nothing named', async (_, at, mainColumn, draftColumn) => {
    const base = tableBook({ note: 'base' });
    const main = await withColumnInserted(tableBook({ note: 'main' }), at, mainColumn);
    const draft = await withColumnInserted(base, at, draftColumn);
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    expect(result.conflicts.map((c) => c.description)).toEqual([]);
    expect(result.notices ?? []).not.toContainEqual(expect.stringMatching(/Note2/));
    const written = await result.write({ base, main, branch: draft });
    const table =
      (await (
        await JSZip.loadAsync(written.buffer)
      )
        .file('xl/tables/table1.xml')
        ?.async('string')) ?? '';
    const names = [...table.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map(([, name]) => name);
    expect(names.filter((name) => name.startsWith('Note'))).toEqual(['Note']);
    expect(written.lost ?? []).toEqual([]);
    expect(result.selfCheck(await xlsxEngine.parse(written.buffer)).ok).toBe(true);
  });
});
