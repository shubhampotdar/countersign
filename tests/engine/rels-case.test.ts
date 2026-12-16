/**
 * Root relationships stored in another case (the sixteenth review, minor 4).
 * Part names do not depend on case, and Excel opens a workbook whose
 * relationships are stored as `_RELS/.rels`; the patch writer looked for
 * `_rels/.rels` alone, so such a file was rebuilt, losing what only the
 * patch writer keeps. It is now patched, its relationships written back under
 * the standard name.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { xlsxEngine } from '../../src/engine/xlsx/engine';
import { itemParts } from './builders/items';
import { buildZip } from './builders/zip';

const rows = [
  ['Name', 'Amount'],
  ['A', 1],
  ['B', 2],
];
const upperRels = (spec: Parameters<typeof itemParts>[0]) =>
  buildZip(
    itemParts(spec).map((entry) =>
      entry.name === '_rels/.rels' ? { ...entry, name: '_RELS/.rels' } : entry,
    ),
  );

describe('root relationships stored as _RELS/.rels (the sixteenth review, minor 4)', () => {
  it('a merge is patched, not rebuilt, and the file holds its relationships under the standard name', async () => {
    const base = upperRels({ sheets: [{ name: 'S', rows }] });
    const main = upperRels({ sheets: [{ name: 'S', rows: [...rows, ['C', 3]] }] });
    const draft = upperRels({ sheets: [{ name: 'S', rows: [rows[0], ['A', 10], rows[2]] }] });
    const [b, m, d] = await Promise.all([base, main, draft].map((file) => xlsxEngine.parse(file)));
    const result = xlsxEngine.merge(b, m, d, {});
    const written = await result.write({ base, main, branch: draft });
    expect(written.writer).toBe('patch');
    expect(result.selfCheck(await xlsxEngine.parse(written.buffer)).ok).toBe(true);
    const names = Object.keys((await JSZip.loadAsync(written.buffer)).files);
    expect(names).toContain('_rels/.rels');
    expect(names).not.toContain('_RELS/.rels');
  });
});
